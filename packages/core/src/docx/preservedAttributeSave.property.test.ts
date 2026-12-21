/**
 * An op's attribute remainder: apply refuses it, or a save writes it and a
 * reopen reads it back. Every remainder slot an op can carry is a carrier
 * here: runs, paragraphs and their property bags, table rows, sections and
 * the numbering part.
 */
import { expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";

import type {
  Document,
  NumberingDefinitions,
  Paragraph,
  PreservedAttribute,
  Table,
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

const baseDocument = async (): Promise<Document> => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  zip.set("word/document.xml", DOCUMENT_XML);
  return parseDocx((await zip.generate()).buffer, { preloadFonts: false });
};

type Attributes = PreservedAttribute[];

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

/** One op per remainder slot an op can carry, holding `attributes` there. */
const CARRIERS = {
  run: (_document: Document, run: Attributes) =>
    insertedParagraph(undefined, { run }),
  paragraph: (_document: Document, paragraph: Attributes) =>
    insertedParagraph(undefined, { paragraph }),
  spacing: (_document: Document, attributes: Attributes) =>
    insertedParagraph({
      spaceAfter: 120,
      spacingPreservedAttributes: attributes,
    }),
  indent: (_document: Document, attributes: Attributes) =>
    insertedParagraph({
      indentLeft: 720,
      indentPreservedAttributes: attributes,
    }),
  paragraphBorder: (_document: Document, attributes: Attributes) =>
    insertedParagraph({
      borders: {
        top: { style: "single", size: 4, preservedAttributes: attributes },
      },
    }),
  paragraphShading: (_document: Document, attributes: Attributes) =>
    insertedParagraph({
      shading: {
        fill: { rgb: "CCCCCC" },
        pattern: "clear",
        preservedAttributes: attributes,
      },
    }),
  tabStop: (_document: Document, attributes: Attributes) =>
    insertedParagraph({
      tabs: [
        { position: 720, alignment: "left", preservedAttributes: attributes },
      ],
    }),
  frame: (_document: Document, attributes: Attributes) =>
    insertedParagraph({
      frame: { width: 2000, preservedAttributes: attributes },
    }),
  runShading: (_document: Document, attributes: Attributes): DocumentOp => ({
    type: DOCUMENT_OP_TYPES.SET_RUN_PROPS,
    from: { story: OP_STORIES.MAIN, blockId: BLOCK_ID, offset: 0 },
    to: { story: OP_STORIES.MAIN, blockId: BLOCK_ID, offset: 3 },
    patch: {
      shading: {
        fill: { rgb: "CCCCCC" },
        pattern: "clear",
        preservedAttributes: attributes,
      },
    },
  }),
  tableRow: (document: Document, attributes: Attributes): DocumentOp => {
    const expected = tableOf(document);
    const table = structuredClone(expected);
    for (const row of table.rows) row.preservedAttributes = attributes;
    return {
      type: DOCUMENT_OP_TYPES.SET_TABLE,
      story: OP_STORIES.MAIN,
      blockId: CELL_BLOCK_ID,
      expected,
      table,
    };
  },
  section: (_document: Document, attributes: Attributes): DocumentOp => ({
    type: DOCUMENT_OP_TYPES.SET_SECTION_PROPS,
    sectionIndex: 0,
    patch: { preservedAttributes: attributes },
  }),
  numbering: numberingOp("numbering"),
  abstractNum: numberingOp("abstractNum"),
  level: numberingOp("level"),
  num: numberingOp("num"),
  levelOverride: numberingOp("levelOverride"),
} as const satisfies Record<
  string,
  (document: Document, attributes: Attributes) => DocumentOp
>;

const SLOTS = Object.keys(CARRIERS).filter(
  (key): key is keyof typeof CARRIERS => Object.hasOwn(CARRIERS, key),
);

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
  const base = await baseDocument();
  for (const slot of SLOTS) {
    const attribute = { namespace: OOXML_NS.w, name: "zq", value: slot };
    const applied = applyDocumentOps(base, [CARRIERS[slot](base, [attribute])]);
    if (applied.isErr()) throw applied.error;
    const reopened = await parseDocx(
      await repackDocx(applied.value.document, { updateModifiedDate: false }),
      { preloadFonts: false },
    );
    expect({ slot, found: remainderOf(reopened.package) }).toEqual({
      slot,
      found: expect.arrayContaining([attribute]),
    });
  }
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
    await repackDocx(undone.value.document, { updateModifiedDate: false });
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
    fc.asyncProperty(
      fc.constantFrom(...SLOTS),
      attributeCaseArbitrary,
      async (slot, { admissible, attribute }) => {
        const applied = applyDocumentOps(base, [
          CARRIERS[slot](base, [attribute]),
        ]);
        if (!admissible) {
          expect(applied.isErr()).toBe(true);
          return;
        }
        if (applied.isErr()) throw applied.error;
        const saved = await repackDocx(applied.value.document, {
          updateModifiedDate: false,
        });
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
