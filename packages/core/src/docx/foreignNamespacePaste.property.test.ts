/**
 * Paragraphs pasted from a document that binds a prefix to another namespace.
 *
 * Both documents spell their foreign namespace `x`. After the paste the
 * destination writes the pasted namespace under another prefix, so a save
 * keeps every attribute in its own namespace; two replicas applying the same
 * paste save the same bytes, and the destination's untouched paragraph keeps
 * its source bytes.
 */
import { describe, expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";

import {
  type Document,
  foreignAttributesOf,
  type Paragraph,
  type PreservedAttribute,
} from "@stll/docx-core/model";
import {
  applyDocumentOp,
  DOCUMENT_OP_TYPES,
  normalizeForOps,
  OP_STORIES,
} from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { buildRawPackage, WORD_STYLES } from "../__tests__/documentShapes";
import { parseDocx } from "./parser";
import { createEmptyDocx, repackDocx } from "./rezip";
import { serializeDocument } from "./serializer/documentSerializer";
import { spelledForKeptRoot } from "./storyBlockReplay";

setDefaultTimeout(propertyTestTimeout(60_000));

const XML_DECLARATION =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const W_NAMESPACE =
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const W14_NAMESPACE = "http://schemas.microsoft.com/office/word/2010/wordml";
const MC_NAMESPACE =
  "http://schemas.openxmlformats.org/markup-compatibility/2006";
const DESTINATION_NAMESPACE = "urn:example:destination";

const kept = (value: string) =>
  `<w:p w14:paraId="00000001" x:fa="${value}"><w:r><w:t>kept</w:t></w:r></w:p>`;

type SourceOptions = {
  namespace: string;
  paragraphs: string;
};

const documentXml = ({ namespace, paragraphs }: SourceOptions): string =>
  `${XML_DECLARATION}<w:document xmlns:w="${W_NAMESPACE}" xmlns:w14="${W14_NAMESPACE}" xmlns:x="${namespace}" xmlns:mc="${MC_NAMESPACE}" mc:Ignorable="w14 x"><w:body>${paragraphs}<w:sectPr/></w:body></w:document>`;

const read = async (xml: string): Promise<Document> => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  zip.set("word/document.xml", xml);
  return parseDocx((await zip.generate()).buffer, { preloadFonts: false });
};

type PasteCase = {
  pastedNamespace: string;
  values: string[];
  keptValue: string;
};

const pasteAndSave = async (
  destination: Document,
  pasted: readonly Paragraph[],
): Promise<{ saved: string; reread: Document }> => {
  const applied = applyDocumentOp(normalizeForOps(destination), {
    type: DOCUMENT_OP_TYPES.INSERT_BLOCKS,
    story: OP_STORIES.MAIN,
    at: { type: "after", blockId: "00000001" },
    blocks: structuredClone(pasted),
  });
  if (applied.isErr()) throw applied.error;
  const zip = await ZipArchive.read(await repackDocx(applied.value.document));
  const saved = (await zip.entry("word/document.xml")?.text()) ?? "";
  const reread = await parseDocx((await zip.generate()).buffer, {
    preloadFonts: false,
  });
  return { saved, reread };
};

const checkPaste = async ({
  pastedNamespace,
  values,
  keptValue,
}: PasteCase): Promise<void> => {
  const destinationXml = documentXml({
    namespace: DESTINATION_NAMESPACE,
    paragraphs: kept(keptValue),
  });
  const source = await read(
    documentXml({
      namespace: pastedNamespace,
      paragraphs: values
        .map(
          (value, index) =>
            `<w:p w14:paraId="${(0x100 + index).toString(16).padStart(8, "0")}" x:fb="${value}"><w:r><w:t>p</w:t></w:r></w:p>`,
        )
        .join(""),
    }),
  );
  const pasted = source.package.document.content.filter(
    (block): block is Paragraph => block.type === "paragraph",
  );
  const left = await pasteAndSave(await read(destinationXml), pasted);
  const right = await pasteAndSave(await read(destinationXml), pasted);
  // Two replicas of the same paste save the same bytes.
  expect(right.saved).toBe(left.saved);
  // The untouched paragraph keeps its source bytes.
  expect(left.saved).toContain(kept(keptValue));
  // Each namespace keeps its own attributes after a reread.
  const attributes = foreignAttributesOf(left.reread.package.document);
  expect(
    attributes
      .filter(({ namespace }) => namespace === DESTINATION_NAMESPACE)
      .map(({ value }) => value),
  ).toEqual([keptValue]);
  expect(
    attributes
      .filter(({ namespace }) => namespace === pastedNamespace)
      .map(({ value }) => value),
  ).toEqual(values);
  const prefixes = left.reread.package.foreignNamespaces?.prefixes;
  const uris = [...(prefixes?.values() ?? [])].map(({ uri }) => uri);
  expect(new Set(uris).size).toBe(uris.length);
};

describe("pasting a foreign namespace under a prefix the destination writes", () => {
  test("both namespaces survive the save, the same on every replica", async () => {
    await assertProperty(
      fc.asyncProperty(
        fc.record({
          pastedNamespace: fc
            .stringMatching(/^[a-z]{1,8}$/u)
            .map((tail) => `urn:example:pasted:${tail}`),
          values: fc.array(fc.stringMatching(/^[a-z0-9]{0,6}$/u), {
            minLength: 1,
            maxLength: 6,
          }),
          keptValue: fc.stringMatching(/^[a-z0-9]{0,6}$/u),
        }),
        checkPaste,
      ),
      {
        id: "a pasted foreign namespace survives a save beside the destination's own under the same prefix",
        numRuns: 20,
      },
    );
  });
});

const sourceParagraphs = (firstId: string) =>
  [0, 1, 2].map(
    (offset) =>
      `<w:p   mc:MustUnderstand="x"  w14:paraId="${String(Number(firstId) + offset).padStart(8, "0")}" ><w:r ><w:t>source${offset}</w:t></w:r></w:p>`,
  );

const expectSameReplay = ({
  paragraphs,
  control,
  saved,
  replay,
}: {
  paragraphs: string[];
  control: string;
  saved: string;
  replay: boolean;
}) => {
  for (const paragraph of paragraphs) {
    expect(control.includes(paragraph)).toBe(replay);
    expect(saved.includes(paragraph)).toBe(replay);
  }
  for (const text of ["source0", "new", "source1", "source2"])
    expect(saved).toContain(text);
};

test("a paste keeps the destination's compatibility list and the peer's prefix distinct", async () => {
  const destination = await read(
    documentXml({
      namespace: DESTINATION_NAMESPACE,
      paragraphs: sourceParagraphs("00000001").join(""),
    }),
  );
  expect(destination.package.foreignNamespaces).toBeUndefined();
  const pasted = await read(
    documentXml({
      namespace: "urn:pasted",
      paragraphs:
        '<w:p w14:paraId="00000009" x:flag="pasted"><w:r><w:t>new</w:t></w:r></w:p>',
    }),
  );
  const blocks = pasted.package.document.content.filter(
    (block): block is Paragraph => block.type === "paragraph",
  );
  for (const replica of [destination, structuredClone(destination)]) {
    const op = {
      type: DOCUMENT_OP_TYPES.INSERT_BLOCKS,
      story: OP_STORIES.MAIN,
      at: { type: "after", blockId: "00000001" },
      blocks: structuredClone(blocks),
    } as const;
    const paste = (prefix: string) => {
      const copy = structuredClone(op.blocks);
      for (const attribute of foreignAttributesOf(copy))
        attribute.foreignNamespace.preferredPrefix = prefix;
      return applyDocumentOp(normalizeForOps(replica), {
        ...op,
        blocks: copy,
      }).unwrap().document;
    };
    const applied = paste("x");
    const control = paste("x2");
    const snapshot = structuredClone(applied.package.foreignNamespaces);
    expect(snapshot?.prefixes.get("x")?.uri).toBe("urn:pasted");
    for (const bodyAuthority of ["model", "canonical"] as const) {
      const saved = await repackDocx(applied, {
        bodyAuthority,
        updateModifiedDate: false,
      });
      const xml = await (
        await ZipArchive.read(saved)
      )
        .entry("word/document.xml")
        ?.text();
      const reference = await ZipArchive.read(
        await repackDocx(control, { bodyAuthority, updateModifiedDate: false }),
      );
      expectSameReplay({
        paragraphs: sourceParagraphs("00000001"),
        control: (await reference.entry("word/document.xml")?.text()) ?? "",
        saved: xml ?? "",
        replay: bodyAuthority === "canonical" && replica === destination,
      });
      expect(xml).toContain(`xmlns:x="${DESTINATION_NAMESPACE}"`);
      expect(xml).toContain('mc:MustUnderstand="x"');
      const reread = await parseDocx(saved, { preloadFonts: false });
      expect(
        foreignAttributesOf(reread.package.document).at(0)?.namespace,
      ).toBe("urn:pasted");
      expect(applied.package.foreignNamespaces).toEqual(snapshot);
      expect(
        foreignAttributesOf(applied.package.document).at(0)?.foreignNamespace
          .preferredPrefix,
      ).toBe("x");
    }
  }
});

const stories = ["header", "footer", "footnote", "endnote"] as const;

test("each story respells a conflicting pasted attribute only in its own part", async () => {
  await assertProperty(
    fc.asyncProperty(
      fc.constantFrom(...stories),
      fc.integer({ min: 1, max: 999 }),
      async (kind, n) => {
        const uri = `urn:pasted:${n}`;
        const parts = stories.map((name, index) => {
          const note = name === "footnote" || name === "endnote";
          const root = note
            ? name + "s"
            : { header: "hdr", footer: "ftr" }[name];
          const type = note ? root : name;
          const paraId = "100000" + index + "0";
          const paragraphs = sourceParagraphs(paraId);
          let second = "";
          if (note) {
            const first = paragraphs.at(0);
            if (first === undefined)
              throw new TypeError("Expected first note paragraph");
            const style =
              name === "footnote" ? "FootnoteReference" : "EndnoteReference";
            const marked = first.replace(
              "<w:r >",
              `<w:r><w:rPr><w:rStyle w:val="${style}"/></w:rPr><w:${name}Ref/></w:r><w:r >`,
            );
            paragraphs[0] = marked;
            second = `<w:${name}  w:id="2">${marked.replace(paraId, "300000" + index + "0")}</w:${name}>`;
          }
          const paragraph = paragraphs.join("");
          return {
            name,
            paragraphs,
            second,
            paraId,
            path: `word/${name}${note ? "s" : "1"}.xml`,
            relationshipId: "rId" + name,
            relationshipType: type,
            contentType: `application/vnd.openxmlformats-officedocument.wordprocessingml.${type}+xml`,
            body: `<w:${root} xmlns:w="${W_NAMESPACE}" xmlns:w14="${W14_NAMESPACE}" xmlns:x="${DESTINATION_NAMESPACE}" xmlns:mc="${MC_NAMESPACE}">${note ? `<w:${name} w:id="1">${paragraph}</w:${name}>${second}` : paragraph}</w:${root}>`,
          };
        });
        const input = await buildRawPackage({
          styles: WORD_STYLES,
          parts,
          body: '<w:p><w:r><w:footnoteReference w:id="1"/><w:endnoteReference w:id="1"/><w:footnoteReference w:id="2"/><w:endnoteReference w:id="2"/></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rIdheader"/><w:footerReference w:type="default" r:id="rIdfooter"/></w:sectPr>',
        });
        const original = await ZipArchive.read(input);
        const base = await parseDocx(Uint8Array.from(input).buffer, {
          preloadFonts: false,
        });
        const target = parts.find((part) => part.name === kind);
        if (!target) throw new TypeError("Expected story");
        const paste = (preferredPrefix: string) =>
          applyDocumentOp(normalizeForOps(base), {
            type: DOCUMENT_OP_TYPES.INSERT_BLOCKS,
            story:
              kind === "header" || kind === "footer"
                ? { kind, rId: target.relationshipId }
                : { kind, id: 1 },
            at: { type: "after", blockId: target.paraId },
            blocks: [
              {
                type: "paragraph",
                paraId: "20000001",
                content: [
                  { type: "run", content: [{ type: "text", text: "new" }] },
                ],
                preservedAttributes: [
                  {
                    name: "flag",
                    namespace: uri,
                    value: "pasted",
                    foreignNamespace: {
                      preferredPrefix,
                      compatibility: "required",
                    },
                  },
                ],
              },
            ],
          }).unwrap().document;
        const applied = paste("x");
        const control = paste("x2");
        expect(applied.package.foreignNamespaces?.prefixes.get("x")?.uri).toBe(
          uri,
        );
        for (const bodyAuthority of ["canonical", "model"] as const) {
          const reference = await ZipArchive.read(
            await repackDocx(control, {
              bodyAuthority,
              updateModifiedDate: false,
            }),
          );
          const bytes = await repackDocx(applied, {
            bodyAuthority,
            updateModifiedDate: false,
          });
          const saved = await ZipArchive.read(bytes);
          await Promise.all(
            parts.map(async (part) => {
              const xml = await saved.entry(part.path)?.text();
              if (part !== target) {
                const before = await original.entry(part.path)?.text();
                expect(before).toBeDefined();
                expect(xml).toBe(before);
              } else {
                const controlXml =
                  (await reference.entry(part.path)?.text()) ?? "";
                expectSameReplay({
                  paragraphs: part.paragraphs,
                  control: controlXml,
                  saved: xml ?? "",
                  replay: part.name === "header" || part.name === "footer",
                });
                if (part.name === "footnote" || part.name === "endnote") {
                  expect(part.second.length).toBeGreaterThan(0);
                  expect(controlXml).toContain(part.second);
                  expect(xml).toContain(part.second);
                }
                expect(xml).toContain(`xmlns:x="${DESTINATION_NAMESPACE}"`);
                expect(xml).toContain('mc:MustUnderstand="x"');
              }
            }),
          );
          const reopened = await parseDocx(bytes, { preloadFonts: false });
          expect(
            foreignAttributesOf(reopened.package).map((a) => a.namespace),
          ).toEqual([uri]);
          expect(
            foreignAttributesOf(applied.package).at(0)?.foreignNamespace
              .preferredPrefix,
          ).toBe("x");
        }
      },
    ),
    {
      id: "story-local-prefix-collision",
      numRuns: 12,
      examples: [
        ["header", 1],
        ["footer", 2],
        ["footnote", 3],
        ["endnote", 4],
      ],
    },
  );
});

const declarations = `xmlns:w="${W_NAMESPACE}" xmlns:mc="${MC_NAMESPACE}" xmlns:x="${DESTINATION_NAMESPACE}"`;
const required =
  '<w:p mc:MustUnderstand="x"><w:r><w:t>original</w:t></w:r></w:p>';
const hostSource = async () => {
  const zip = await ZipArchive.read(
    await buildRawPackage({
      styles: `<w:styles ${declarations}></w:styles>`,
      body: `<w:p/><w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr>`,
      parts: [
        {
          path: "word/header1.xml",
          relationshipId: "rIdHeader",
          relationshipType: "header",
          body: `<w:hdr ${declarations}>${required}</w:hdr>`,
        },
        {
          path: "word/comments.xml",
          relationshipId: "rIdComments",
          relationshipType: "comments",
          body: `<w:comments ${declarations}><w:comment w:id="1" w:author="A">${required}</w:comment></w:comments>`,
        },
        {
          path: "word/numbering.xml",
          relationshipId: "rIdNumbering",
          relationshipType: "numbering",
          body: `<w:numbering ${declarations}></w:numbering>`,
        },
      ],
    }),
  );
  zip.set(
    "word/document.xml",
    `<w:document ${declarations} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>${required}<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr></w:body></w:document>`,
  );
  return parseDocx((await zip.generate()).buffer, { preloadFonts: false });
};

for (const part of [
  "document",
  "styles",
  "numbering",
  "header1",
  "comments",
] as const)
  for (const claims of ["absent", "unrelated"] as const)
    test(`host-built ${part} attributes survive ${claims} claims`, async () => {
      const doc = await hostSource();
      const pkg = doc.package;
      expect(pkg.foreignNamespaces).toBeUndefined();
      if (claims === "unrelated")
        pkg.foreignNamespaces = {
          prefixes: new Map([
            ["x2", { uri: "urn:other", compatibility: "required" }],
          ]),
        };
      const attribute = {
        name: "flag",
        namespace: "urn:pasted",
        value: "1",
        foreignNamespace: {
          preferredPrefix: "x",
          compatibility: "required",
        },
      } satisfies PreservedAttribute;
      const preservedAttributes = [attribute];
      const paragraph: Paragraph = {
        type: "paragraph",
        content: [],
        preservedAttributes,
      };
      switch (part) {
        case "document":
          pkg.document.content.push(paragraph);
          break;
        case "styles":
          pkg.styles = {
            styles: [
              {
                styleId: "Added",
                type: "paragraph",
                pPr: {
                  spaceAfter: 120,
                  spacingPreservedAttributes: preservedAttributes,
                },
              },
            ],
          };
          break;
        case "numbering":
          pkg.numbering = {
            abstractNums: [
              { abstractNumId: 5, levels: [], preservedAttributes },
            ],
            nums: [{ numId: 7, abstractNumId: 5 }],
          };
          break;
        case "header1":
          pkg.headers?.get("rIdHeader")?.content.push(paragraph);
          break;
        case "comments":
          pkg.document.comments?.at(0)?.content.push(paragraph);
          break;
      }
      const bytes = await repackDocx(doc, { bodyAuthority: "model" });
      const xml = await (
        await ZipArchive.read(bytes)
      )
        .entry(`word/${part}.xml`)
        ?.text();
      expect(xml).toContain(`xmlns:x="${DESTINATION_NAMESPACE}"`);
      expect(xml).toContain(
        claims === "absent" ? 'x2:flag="1"' : 'x3:flag="1"',
      );
      if (part !== "styles" && part !== "numbering")
        expect(xml).toContain('mc:MustUnderstand="x"');
      const reopened = await parseDocx(bytes, { preloadFonts: false });
      expect(
        foreignAttributesOf(reopened.package).map((a) => a.namespace),
      ).toContain("urn:pasted");
      expect(attribute.foreignNamespace.preferredPrefix).toBe("x");
    });

test("a claim used only in the body leaves unrelated story and definition models alone", async () => {
  const { package: pkg } = await hostSource();
  const bindings = new Map([["x", DESTINATION_NAMESPACE]]);
  const claimed = {
    prefixes: new Map([
      ["x", { uri: "urn:pasted", compatibility: "required" as const }],
    ]),
  };
  for (const model of [
    pkg.headers?.get("rIdHeader"),
    pkg.styles,
    pkg.numbering,
    [{ id: 1, content: [] }],
  ]) {
    expect(model).toBeDefined();
    expect(spelledForKeptRoot({ model, claimed, bindings })).toBe(model);
  }
});

test("a captured body binding reserves its prefix without a supplied source XML", async () => {
  const doc = await read(
    documentXml({ namespace: DESTINATION_NAMESPACE, paragraphs: required })
      .replace(` xmlns:x="${DESTINATION_NAMESPACE}"`, "")
      .replace("<w:body>", `<w:body xmlns:x="${DESTINATION_NAMESPACE}">`),
  );
  doc.package.document.content.push({
    type: "paragraph",
    content: [],
    preservedAttributes: [
      {
        name: "flag",
        namespace: "urn:pasted",
        value: "1",
        foreignNamespace: { preferredPrefix: "x", compatibility: "required" },
      },
    ],
  });
  const xml = serializeDocument(doc, undefined, { bodyAuthority: "canonical" });
  expect(xml).toContain('xmlns:x2="urn:pasted"');
  expect(xml).toContain('x2:flag="1"');
});

test("a note stays byte identical when its package claim conflicts with the root", async () => {
  const note = `<w:footnotes ${declarations} xmlns:w14="${W14_NAMESPACE}"><w:footnote w:id="1"><w:p   xmlns:q="urn:pasted" q:flag="1" w14:paraId="20000001"><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r><w:r><w:t>note</w:t></w:r></w:p></w:footnote></w:footnotes>`;
  const path = "word/footnotes.xml";
  const bytes = await buildRawPackage({
    styles: WORD_STYLES,
    body: '<w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p>',
    parts: [
      {
        path,
        body: note,
        relationshipId: "rIdNotes",
        relationshipType: "footnotes",
      },
    ],
  });
  const doc = await parseDocx(Uint8Array.from(bytes).buffer, {
    preloadFonts: false,
  });
  doc.package.foreignNamespaces = {
    prefixes: new Map([
      ["x", { uri: "urn:pasted", compatibility: "required" }],
    ]),
  };
  for (const attribute of foreignAttributesOf(doc.package.footnotes))
    attribute.foreignNamespace.preferredPrefix = "x";
  const saved = await ZipArchive.read(
    await repackDocx(doc, { bodyAuthority: "canonical" }),
  );
  expect(await saved.entry(path)?.text()).toBe(note);
});
