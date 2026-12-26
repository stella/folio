/**
 * An op's attribute remainder: apply refuses it, or a save writes it and a
 * reopen reads it back. Every remainder slot an op can carry is a carrier
 * here: runs, paragraphs, tables, cells and their property sets, inline and
 * in style definitions, table rows, sections and the numbering part.
 */
import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  type BorderSpec,
  type DocDefaults,
  type Document,
  foreignAttributesOf,
  type NumberingDefinitions,
  type Paragraph,
  type ParagraphFormatting,
  type PreservedAttribute,
  type ShadingProperties,
  type Style,
  type StyleDefinitions,
  type Table,
  type TableCellFormatting,
  type TableFormatting,
  type TextFormatting,
} from "@stll/docx-core/model";
import {
  applyDocumentOps,
  DOCUMENT_OP_REFUSAL_REASONS,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
  packageResourcesOpOf,
} from "@stll/docx-core/ops";
import {
  OOXML_NS,
  XML_NAMESPACE_URI,
  XMLNS_NAMESPACE_URI,
} from "@stll/docx-core/xml/namespaces";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { parseDocx } from "./parser";
import { createEmptyDocx, repackDocx } from "./rezip";

setDefaultTimeout(propertyTestTimeout(120_000));

const BLOCK_ID = "10000001";
const CELL_BLOCK_ID = "10000002";
const INSERTED_ID = "20000001";

const DOCUMENT_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${OOXML_NS.w}" xmlns:w14="${OOXML_NS.w14}"><w:body><w:p w14:paraId="${BLOCK_ID}"><w:r><w:t>abc</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p w14:paraId="${CELL_BLOCK_ID}"><w:r><w:t>c</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p w14:paraId="10000003"/><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`;

/** How the kept definition parts spell the WordprocessingML namespace. */
const SPELLINGS = ["w", "ns0"] as const;
type Spelling = (typeof SPELLINGS)[number];

/** `xml` with its `w:` names and binding spelled `prefix:`. */
const respelled = (xml: string, prefix: Spelling): string =>
  xml
    .replaceAll(/(<\/?|\s)w:/gu, `$1${prefix}:`)
    .replaceAll("xmlns:w=", `xmlns:${prefix}=`);

/**
 * The base holds a styles and a numbering part of its own, so a save splices
 * definitions into the kept part rather than writing it whole.
 */
const baseDocument = async (
  spelling: Spelling = "w",
  rootDeclarations = "",
): Promise<Document> => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  // Extra declarations on the kept definition parts' roots.
  const declared = (xml: string) =>
    xml.replace(
      /<([^\s?!>]+:(?:document|styles|numbering)) /u,
      `<$1 ${rootDeclarations} `,
    );
  zip.set("word/document.xml", declared(DOCUMENT_XML));
  zip.set(
    "word/styles.xml",
    declared(
      respelled((await zip.entry("word/styles.xml")?.text()) ?? "", spelling),
    ),
  );
  zip.set(
    "word/numbering.xml",
    declared(
      respelled(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${OOXML_NS.w}"></w:numbering>`,
        spelling,
      ),
    ),
  );
  const relationships =
    (await zip.entry("word/_rels/document.xml.rels")?.text()) ?? "";
  zip.set(
    "word/_rels/document.xml.rels",
    relationships.replace(
      "</Relationships>",
      '<Relationship Id="rIdNumbering" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>',
    ),
  );
  const contentTypes = (await zip.entry("[Content_Types].xml")?.text()) ?? "";
  zip.set(
    "[Content_Types].xml",
    contentTypes.replace(
      "</Types>",
      '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>',
    ),
  );
  return parseDocx((await zip.generate()).buffer, { preloadFonts: false });
};

type Attributes = PreservedAttribute[];

// The save an edited session makes: only it writes a changed definition the
// styles part already holds.
const SAVE = { updateModifiedDate: false, bodyAuthority: "canonical" } as const;

const insertedParagraph = (
  formatting: Paragraph["formatting"],
  attributes: { paragraph?: Attributes; run?: Attributes } = {},
): DocumentOp => ({
  type: DOCUMENT_OP_TYPES.INSERT_BLOCKS,
  story: OP_STORIES.MAIN,
  at: { type: "after", blockId: BLOCK_ID },
  blocks: [
    {
      type: "paragraph",
      paraId: INSERTED_ID,
      ...(formatting === undefined ? {} : { formatting }),
      ...(attributes.paragraph === undefined
        ? {}
        : { preservedAttributes: attributes.paragraph }),
      content: [
        {
          type: "run",
          content: [{ type: "text", text: "x" }],
          ...(attributes.run === undefined
            ? {}
            : { preservedAttributes: attributes.run }),
        },
      ],
    },
  ],
});

const tableOf = (document: Document): Table => {
  const table = document.package.document.content.find(
    (block) => block.type === "table",
  );
  if (table?.type !== "table") throw new TypeError("The base lost its table.");
  return table;
};

const numberingWith = (
  slot: "numbering" | "abstractNum" | "level" | "num" | "levelOverride",
  attributes: Attributes,
): NumberingDefinitions => {
  const at = <Key extends typeof slot>(key: Key) =>
    slot === key ? { preservedAttributes: attributes } : {};
  return {
    abstractNums: [
      {
        abstractNumId: 5,
        levels: [
          {
            ilvl: 0,
            start: 1,
            numFmt: "decimal",
            lvlText: "%1.",
            ...at("level"),
          },
        ],
        ...at("abstractNum"),
      },
    ],
    nums: [
      {
        numId: 7,
        abstractNumId: 5,
        levelOverrides: [{ ilvl: 0, startOverride: 2, ...at("levelOverride") }],
        ...at("num"),
      },
    ],
    ...at("numbering"),
  };
};

const numberingOp =
  (slot: Parameters<typeof numberingWith>[0]) =>
  (document: Document, attributes: Attributes): DocumentOp =>
    packageResourcesOpOf({
      before: document,
      after: {
        ...document,
        package: {
          ...document.package,
          numbering: numberingWith(slot, attributes),
        },
      },
    });

type Carrier = (document: Document, attributes: Attributes) => DocumentOp;

const shading = (attributes: Attributes): ShadingProperties => ({
  fill: { rgb: "CCCCCC" },
  pattern: "clear",
  preservedAttributes: attributes,
});

const border = (attributes: Attributes): BorderSpec => ({
  style: "single",
  size: 4,
  preservedAttributes: attributes,
});

/** Each paragraph property set with a remainder slot, holding `attributes`. */
const PARAGRAPH_FORMATTING = {
  spacing: (attributes: Attributes): ParagraphFormatting => ({
    spaceAfter: 120,
    spacingPreservedAttributes: attributes,
  }),
  indent: (attributes: Attributes): ParagraphFormatting => ({
    indentLeft: 720,
    indentPreservedAttributes: attributes,
  }),
  paragraphBorder: (attributes: Attributes): ParagraphFormatting => ({
    borders: { top: border(attributes) },
  }),
  paragraphShading: (attributes: Attributes): ParagraphFormatting => ({
    shading: shading(attributes),
  }),
  tabStop: (attributes: Attributes): ParagraphFormatting => ({
    tabs: [
      { position: 720, alignment: "left", preservedAttributes: attributes },
    ],
  }),
  frame: (attributes: Attributes): ParagraphFormatting => ({
    frame: { width: 2000, preservedAttributes: attributes },
  }),
};

const runShading = (attributes: Attributes): TextFormatting => ({
  shading: shading(attributes),
});

const TABLE_FORMATTING = {
  tableBorder: (attributes: Attributes): TableFormatting => ({
    borders: { top: border(attributes) },
  }),
  tableShading: (attributes: Attributes): TableFormatting => ({
    shading: shading(attributes),
  }),
};

const CELL_FORMATTING = {
  cellBorder: (attributes: Attributes): TableCellFormatting => ({
    borders: { topLeftToBottomRight: border(attributes) },
  }),
  cellShading: (attributes: Attributes): TableCellFormatting => ({
    shading: shading(attributes),
  }),
};

/** The style definitions with `edit` applied, as an op. */
const stylesOp = (
  document: Document,
  edit: (styles: StyleDefinitions) => StyleDefinitions,
): DocumentOp => {
  const styles = document.package.styles;
  if (styles === undefined) throw new TypeError("The base has no styles.");
  return packageResourcesOpOf({
    before: document,
    after: {
      ...document,
      package: { ...document.package, styles: edit(styles) },
    },
  });
};

const withStyle =
  (style: Omit<Style, "styleId" | "name">): Carrier =>
  (document) =>
    stylesOp(document, (styles) => ({
      ...styles,
      styles: [...styles.styles, { styleId: "Zq", name: "Zq", ...style }],
    }));

const withDocDefaults =
  (docDefaults: DocDefaults): Carrier =>
  (document) =>
    stylesOp(document, (styles) => ({ ...styles, docDefaults }));

const atBlock = { story: OP_STORIES.MAIN, blockId: CELL_BLOCK_ID };

/**
 * One op per place an op can carry a remainder slot, holding `attributes`
 * there: each property set inline, in a style, in the document defaults and
 * in a table style condition, plus runs, paragraphs, rows, sections and the
 * numbering part.
 */
const CARRIER_LIST: readonly (readonly [string, Carrier])[] = [
  ["run", (_document, run) => insertedParagraph(undefined, { run })],
  [
    "paragraph",
    (_document, paragraph) => insertedParagraph(undefined, { paragraph }),
  ],
  ...Object.entries(PARAGRAPH_FORMATTING).flatMap(
    ([name, formatting]): (readonly [string, Carrier])[] => [
      [
        name,
        (_document, attributes) => insertedParagraph(formatting(attributes)),
      ],
      [
        `style ${name}`,
        (document, attributes) =>
          withStyle({ type: "paragraph", pPr: formatting(attributes) })(
            document,
            attributes,
          ),
      ],
      [
        `document defaults ${name}`,
        (document, attributes) =>
          withDocDefaults({ pPr: formatting(attributes) })(
            document,
            attributes,
          ),
      ],
      [
        `table style condition ${name}`,
        (document, attributes) =>
          withStyle({
            type: "table",
            tblStylePr: [{ type: "wholeTable", pPr: formatting(attributes) }],
          })(document, attributes),
      ],
    ],
  ),
  [
    "runShading",
    (_document, attributes) => ({
      type: DOCUMENT_OP_TYPES.SET_RUN_PROPS,
      from: { story: OP_STORIES.MAIN, blockId: BLOCK_ID, offset: 0 },
      to: { story: OP_STORIES.MAIN, blockId: BLOCK_ID, offset: 3 },
      patch: runShading(attributes),
    }),
  ],
  [
    "style runShading",
    (document, attributes) =>
      withStyle({ type: "character", rPr: runShading(attributes) })(
        document,
        attributes,
      ),
  ],
  [
    "document defaults runShading",
    (document, attributes) =>
      withDocDefaults({ rPr: runShading(attributes) })(document, attributes),
  ],
  ...Object.entries(TABLE_FORMATTING).flatMap(
    ([name, formatting]): (readonly [string, Carrier])[] => [
      [
        name,
        (_document, attributes) => ({
          type: DOCUMENT_OP_TYPES.SET_TABLE_PROPS,
          ...atBlock,
          patch: formatting(attributes),
        }),
      ],
      [
        `style ${name}`,
        (document, attributes) =>
          withStyle({ type: "table", tblPr: formatting(attributes) })(
            document,
            attributes,
          ),
      ],
    ],
  ),
  ...Object.entries(CELL_FORMATTING).flatMap(
    ([name, formatting]): (readonly [string, Carrier])[] => [
      [
        name,
        (_document, attributes) => ({
          type: DOCUMENT_OP_TYPES.SET_CELL_PROPS,
          story: atBlock.story,
          cells: [{ blockId: atBlock.blockId, patch: formatting(attributes) }],
        }),
      ],
      [
        `style ${name}`,
        (document, attributes) =>
          withStyle({ type: "table", tcPr: formatting(attributes) })(
            document,
            attributes,
          ),
      ],
    ],
  ),
  [
    "tableRow",
    (document, attributes) => {
      const expected = tableOf(document);
      const table = structuredClone(expected);
      for (const row of table.rows) row.preservedAttributes = attributes;
      return {
        type: DOCUMENT_OP_TYPES.SET_TABLE,
        ...atBlock,
        expected,
        table,
      };
    },
  ],
  [
    "section",
    (_document, attributes) => ({
      type: DOCUMENT_OP_TYPES.SET_SECTION_PROPS,
      sectionIndex: 0,
      patch: { preservedAttributes: attributes },
    }),
  ],
  ["numbering", numberingOp("numbering")],
  ["abstractNum", numberingOp("abstractNum")],
  ["level", numberingOp("level")],
  ["num", numberingOp("num")],
  ["levelOverride", numberingOp("levelOverride")],
];

const SLOTS = CARRIER_LIST.map(([slot]) => slot);

const carrierOf = (slot: string): Carrier => {
  const carrier = CARRIER_LIST.find(([name]) => name === slot)?.[1];
  if (carrier === undefined) throw new TypeError(`No carrier for ${slot}.`);
  return carrier;
};

const FOREIGN_URIS = ["urn:example:a", "urn:example:b"] as const;
const FOREIGN_URI_SET: ReadonlySet<string> = new Set(FOREIGN_URIS);
const PREFERRED_PREFIXES = ["x", "w", "1bad", "xmlns", "xmlfoo"] as const;

const valueArbitrary = fc.string({
  unit: fc.constantFrom("a", "&", '"', "<", "'", " ", "é"),
  maxLength: 4,
});

const foreignNamespaceArbitrary = fc.record({
  preferredPrefix: fc.constantFrom(...PREFERRED_PREFIXES),
  compatibility: fc.constantFrom("ignorable", "required"),
});

// Local names no reader models, so a reopen finds them in the remainder.
const localNameArbitrary = fc.constantFrom("zq", "zq1", "_zq", "zq.b", "zqé");

/**
 * A record a save can write, or one with exactly one defect, labelled by
 * construction so the property does not restate the rule it checks.
 */
const attributeCaseArbitrary = fc.oneof(
  fc
    .record({
      name: localNameArbitrary,
      value: valueArbitrary,
      namespace: fc.constantFrom(undefined, OOXML_NS.w, XML_NAMESPACE_URI),
    })
    .map(({ namespace, name, value }) => ({
      admissible: true,
      attribute: {
        ...(namespace === undefined ? {} : { namespace }),
        name,
        value,
      },
    })),
  // Under a prefix, `xmlns` is an ordinary local name.
  fc
    .record({
      name: fc.oneof(localNameArbitrary, fc.constant("xmlns")),
      value: valueArbitrary,
      namespace: fc.constantFrom(...FOREIGN_URIS),
      foreignNamespace: foreignNamespaceArbitrary,
    })
    .map((attribute) => ({ admissible: true, attribute })),
  fc
    .record({
      name: fc.constantFrom("1zq", "zq:b", "w14:paraId", "xmlns", "", "z q"),
      value: valueArbitrary,
      namespace: fc.constantFrom(undefined, OOXML_NS.w),
    })
    .filter(
      ({ name, namespace }) => name !== "xmlns" || namespace === undefined,
    )
    .map(({ namespace, name, value }) => ({
      admissible: false,
      attribute: {
        ...(namespace === undefined ? {} : { namespace }),
        name,
        value,
      },
    })),
  // A namespace no prefix can be bound to, or one that names no binding.
  fc
    .record({
      name: localNameArbitrary,
      value: valueArbitrary,
      namespace: fc.constantFrom(XMLNS_NAMESPACE_URI, "", ...FOREIGN_URIS),
      foreignNamespace: fc.option(foreignNamespaceArbitrary, {
        nil: undefined,
      }),
    })
    .filter(
      ({ namespace, foreignNamespace }) =>
        foreignNamespace === undefined || !FOREIGN_URI_SET.has(namespace),
    )
    .map(({ foreignNamespace, ...attribute }) => ({
      admissible: false,
      attribute: {
        ...attribute,
        ...(foreignNamespace === undefined ? {} : { foreignNamespace }),
      },
    })),
  // A binding record on a namespace the canonical table already spells.
  fc
    .record({
      name: localNameArbitrary,
      value: valueArbitrary,
      foreignNamespace: foreignNamespaceArbitrary,
    })
    .map((attribute) => ({
      admissible: false,
      attribute: { ...attribute, namespace: OOXML_NS.w },
    })),
);

/** Every remainder record `value` holds, as namespace, name and value. */
const remainderOf = (value: unknown): PreservedAttribute[] => {
  const found: PreservedAttribute[] = [];
  const stack: unknown[] = [value];
  const seen = new Set<object>();
  while (stack.length > 0) {
    const node = stack.pop();
    if (typeof node !== "object" || node === null || seen.has(node)) continue;
    seen.add(node);
    if (node instanceof Map) {
      stack.push(...node.values());
      continue;
    }
    if (ArrayBuffer.isView(node) || node instanceof ArrayBuffer) continue;
    for (const [key, child] of Object.entries(node)) {
      if (
        (key === "preservedAttributes" ||
          key.endsWith("PreservedAttributes")) &&
        Array.isArray(child)
      )
        for (const { namespace, name, value: text } of child)
          found.push({
            ...(namespace === undefined ? {} : { namespace }),
            name,
            value: text,
          });
      stack.push(child);
    }
  }
  return found;
};

const plain = ({ namespace, name, value }: PreservedAttribute) => ({
  ...(namespace === undefined ? {} : { namespace }),
  name,
  value,
});

test("every carrier takes a writable attribute and reopens with it", async () => {
  const lost: string[] = [];
  for (const spelling of SPELLINGS) {
    // oxlint-disable-next-line no-await-in-loop -- one base per spelling, built once
    const base = await baseDocument(spelling);
    for (const [slot, carrier] of CARRIER_LIST) {
      const attributes: Attributes = [
        { namespace: OOXML_NS.w, name: "zq", value: slot },
        {
          namespace: "urn:example:a",
          name: "zq",
          value: slot,
          foreignNamespace: {
            preferredPrefix: "x",
            compatibility: "ignorable",
          },
        },
      ];
      const applied = applyDocumentOps(base, [carrier(base, attributes)]);
      if (applied.isErr()) {
        lost.push(`${spelling} ${slot}: ${applied.error.message}`);
        continue;
      }
      // oxlint-disable-next-line no-await-in-loop -- each carrier saves on its own
      const saved = await repackDocx(applied.value.document, SAVE);
      // oxlint-disable-next-line no-await-in-loop -- each carrier reopens on its own
      const reopened = await parseDocx(saved, { preloadFonts: false });
      const found = new Set(
        remainderOf(reopened.package).map((attribute) =>
          JSON.stringify(attribute),
        ),
      );
      if (
        !attributes.every((attribute) =>
          found.has(JSON.stringify(plain(attribute))),
        )
      )
        lost.push(`${spelling} ${slot}`);
    }
  }
  expect(lost).toEqual([]);
});

test("a record keeps its namespace where the kept root binds its prefix to another", async () => {
  const KEPT = "urn:example:kept";
  const RECORD = "urn:example:record";
  const lost: string[] = [];
  for (const spelling of SPELLINGS) {
    // oxlint-disable-next-line no-await-in-loop -- one base per spelling, built once
    const base = await baseDocument(spelling, `xmlns:x="${KEPT}"`);
    const check = async (slot: string, document: Document) => {
      const saved = await repackDocx(document, SAVE);
      const reopened = await parseDocx(saved, { preloadFonts: false });
      const namespaces = remainderOf(reopened.package)
        .filter(({ name, value }) => name === "zq" && value === "1")
        .map(({ namespace }) => namespace);
      if (!namespaces.includes(RECORD) || namespaces.includes(KEPT))
        lost.push(`${spelling} ${slot}: ${namespaces.join(", ")}`);
    };
    for (const [slot, carrier] of CARRIER_LIST) {
      const applied = applyDocumentOps(base, [
        carrier(base, [
          {
            namespace: RECORD,
            name: "zq",
            value: "1",
            foreignNamespace: {
              preferredPrefix: "x",
              compatibility: "required",
            },
          },
        ]),
      ]);
      if (applied.isErr()) {
        lost.push(`${spelling} ${slot}: ${applied.error.message}`);
        continue;
      }
      const { document } = applied.value;
      // oxlint-disable-next-line no-await-in-loop -- each carrier saves on its own
      await check(slot, document);
      // A host may hand the save a model no op admitted. The op's records
      // are its own copies, respelled here with the prefix the kept roots
      // bind elsewhere.
      for (const { foreignNamespace } of foreignAttributesOf(document))
        foreignNamespace.preferredPrefix = "x";
      // oxlint-disable-next-line no-await-in-loop -- each carrier saves on its own
      await check(`unadmitted ${slot}`, document);
    }
  }
  expect(lost).toEqual([]);
});

test("a property patch sets a remainder slot and its undo removes it", async () => {
  const base = await baseDocument();
  const attributes = [{ namespace: OOXML_NS.w, name: "zq", value: "1" }];
  const patches: readonly DocumentOp[] = [
    {
      type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS,
      story: OP_STORIES.MAIN,
      blockId: BLOCK_ID,
      patch: { spaceAfter: 120, spacingPreservedAttributes: attributes },
    },
    {
      type: DOCUMENT_OP_TYPES.SET_SECTION_PROPS,
      sectionIndex: 0,
      patch: { preservedAttributes: attributes },
    },
  ];
  for (const op of patches) {
    const set = applyDocumentOps(base, [op]);
    if (set.isErr()) throw set.error;
    const undone = applyDocumentOps(set.value.document, set.value.inverse);
    if (undone.isErr()) throw undone.error;
    await repackDocx(undone.value.document, SAVE);
  }
  // Outside a patch, a slot holds a list or nothing; a wire op may hold null.
  const inserted = insertedParagraph(undefined, { paragraph: [] });
  if (inserted.type !== DOCUMENT_OP_TYPES.INSERT_BLOCKS)
    throw new Error("expected an insertBlocks op");
  Reflect.set(inserted.blocks[0] ?? {}, "preservedAttributes", null);
  const nulled = applyDocumentOps(base, [inserted]);
  expect(nulled.isErr() && nulled.error.reason).toBe(
    DOCUMENT_OP_REFUSAL_REASONS.INVALID_OPERATION,
  );
});

test("an op's attribute remainder is refused at apply or written by the save", async () => {
  const base = await baseDocument();
  await assertProperty(
    fc.property(
      fc.constantFrom(...SLOTS),
      attributeCaseArbitrary,
      async (slot, { admissible, attribute }) => {
        const applied = applyDocumentOps(base, [
          carrierOf(slot)(base, [attribute]),
        ]);
        if (!admissible) {
          expect(applied.isErr()).toBe(true);
          return;
        }
        if (applied.isErr()) throw applied.error;
        const saved = await repackDocx(applied.value.document, SAVE);
        const reopened = await parseDocx(saved, { preloadFonts: false });
        expect(remainderOf(reopened.package)).toContainEqual(plain(attribute));
      },
    ),
    {
      id: "an op's attribute remainder is refused at apply or written by the save",
      numRuns: 150,
    },
  );
});
