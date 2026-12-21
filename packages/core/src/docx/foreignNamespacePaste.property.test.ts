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
import { parseDocx } from "./parser";
import { createEmptyDocx, repackDocx } from "./rezip";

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
