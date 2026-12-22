import { expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  captureDocumentSourceBaseline,
  getDocumentSourceBaseline,
  getDocumentSourceStyles,
} from "./headerFooterVerbatim";
import { cloneDocumentWithParagraphPropertySources } from "./paragraphPropertySource";
import { parseDocx } from "./parser";
import { createDocx, repackDocx } from "./rezip";
import {
  createSimpleDocument,
  serializeDocument,
} from "./serializer/documentSerializer";
import { readRootNamespaceBindings } from "./serializer/partNamespaces";

const WORD = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const untouched =
  '<q:p xmlns:p14="http://schemas.microsoft.com/office/word/2010/wordml" p14:paraId="11111111">\n<q:r>  <q:t>untouched</q:t> </q:r></q:p>';
// Each paragraph holds an id, so a save adds none to the authored shell.
const source = `<?xml version='1.0' encoding='UTF-8'?>\n<q:document xmlns:q='${WORD}'><q:background q:color='FFFFFF'/>\n<q:body>\n${untouched}\n<!-- authored gap -->\t<q:p xmlns:p14="http://schemas.microsoft.com/office/word/2010/wordml" p14:paraId="22222222"><q:r><q:t>before</q:t></q:r></q:p>\n<q:sectPr><q:pgSz q:w='12240' q:h='15840'/></q:sectPr>\n</q:body></q:document>`;

const parsedSource = async () => {
  const zip = await ZipArchive.read(
    await createDocx(createSimpleDocument([{ text: "seed" }])),
  );
  zip.set("word/document.xml", source);
  return parseDocx((await zip.generate({ compression: "store" })).buffer);
};

test("an untouched tracked link that cannot be regenerated keeps its exact paragraph on save", async () => {
  const kept = untouched.replace(
    "<q:r>  <q:t>untouched</q:t> </q:r>",
    '<q:ins q:id="11" q:author="A"><q:hyperlink q:anchor="outer"><q:bdo q:val="rtl"><q:hyperlink q:anchor="inner"><q:r><q:t>untouched</q:t></q:r></q:hyperlink></q:bdo></q:hyperlink></q:ins>',
  );
  const zip = await ZipArchive.read(
    await createDocx(createSimpleDocument([{ text: "seed" }])),
  );
  zip.set("word/document.xml", source.replace(untouched, kept));
  const document = await parseDocx(
    (await zip.generate({ compression: "store" })).buffer,
  );
  const paragraph = document.package.document.content.at(1);
  if (paragraph?.type !== "paragraph") throw new Error("Missing paragraph");
  paragraph.content = [
    { type: "run", content: [{ type: "text", text: "after" }] },
  ];
  expect(() => serializeDocument(document)).toThrow(
    "A tracked capture containing a hyperlink requires typed content for lifting.",
  );
  const saved = await repackDocx(document, { bodyAuthority: "canonical" });
  const xml = await (
    await ZipArchive.read(saved)
  )
    .entry("word/document.xml")
    ?.text();
  expect(xml).toContain(kept);
  expect(xml).toContain("after");
});

test("trusted body replay preserves authored shell, metadata, gaps and untouched blocks after cloning", async () => {
  const document = cloneDocumentWithParagraphPropertySources(
    await parsedSource(),
  );
  const paragraph = document.package.document.content.at(1);
  if (paragraph?.type !== "paragraph") throw new Error("Missing paragraph");
  paragraph.content = [
    { type: "run", content: [{ type: "text", text: "after" }] },
  ];
  const saved = await repackDocx(document, { bodyAuthority: "canonical" });
  const xml = await (
    await ZipArchive.read(saved)
  )
    .entry("word/document.xml")
    ?.text();
  expect(xml).toContain(untouched);
  expect(xml).toContain("<!-- authored gap -->\t");
  expect(xml).toStartWith(
    `<?xml version='1.0' encoding='UTF-8'?>\n<q:document xmlns:q='${WORD}'>`,
  );
  expect(xml).toContain("<q:background q:color='FFFFFF'/>");
  expect(xml).toContain(
    "<q:sectPr><q:pgSz q:w='12240' q:h='15840'/></q:sectPr>",
  );
  const reopened = await parseDocx(saved);
  const changed = reopened.package.document.content.at(1);
  expect(changed?.type === "paragraph" && changed.content.at(0)).toMatchObject({
    type: "run",
    content: [{ type: "text", text: "after" }],
  });
});

test("document metadata changes serialize from the current model without losing body source", async () => {
  const document = await parsedSource();
  document.package.document.background = { color: { rgb: "ABCDEF" } };
  document.package.document.finalSectionProperties = undefined;
  const xml = serializeDocument(document, undefined, {
    bodyAuthority: "canonical",
  });
  expect(xml).toContain(untouched);
  expect(xml).toContain('w:color="ABCDEF"');
  expect(xml).not.toContain("<q:sectPr>");
});

test("trusted source correspondence failures emit a body diagnostic", async () => {
  const document = await parsedSource();
  const diagnostics: unknown[] = [];
  serializeDocument(document, undefined, {
    bodyAuthority: "canonical",
    xml: source + " ",
    onDiagnostic: (value) => diagnostics.push(value),
  });
  expect(diagnostics).toEqual([
    { type: "sourceReplayMismatch", part: "word/document.xml" },
  ]);
});

test("unchanged trusted bodies replay exact source across clones and key orders", async () => {
  for (const bufferPresence of ["present", "absent"] as const) {
    const parsed = await parsedSource();
    if (bufferPresence === "absent") delete parsed.originalBuffer;
    for (const document of [
      parsed,
      cloneDocumentWithParagraphPropertySources(parsed),
    ]) {
      expect(getDocumentSourceBaseline(document).type).toBe("captured");
      expect(
        serializeDocument(document, undefined, { bodyAuthority: "canonical" }),
      ).toBe(source);
      const { content, ...metadata } = document.package.document;
      document.package.document = { ...metadata, content };
      expect(
        serializeDocument(document, undefined, { bodyAuthority: "canonical" }),
      ).toBe(source);
    }
  }
});

test("trusted clones retain invalid body capture handles instead of recovering package fallback", async () => {
  for (const bufferPresence of ["present", "absent"] as const) {
    for (const invalid of [null, {}, 42]) {
      const document = await parsedSource();
      if (bufferPresence === "absent") delete document.originalBuffer;
      const handle = Object.getOwnPropertySymbols(document.package.document).at(
        0,
      );
      if (!handle) throw new Error("Missing private body capture handle");
      Object.defineProperty(document.package.document, handle, {
        value: invalid,
        enumerable: true,
        configurable: true,
      });
      expect(getDocumentSourceBaseline(document)).toEqual({ type: "mismatch" });
      const cloned = cloneDocumentWithParagraphPropertySources(document);
      expect(getDocumentSourceBaseline(cloned)).toEqual({ type: "mismatch" });
      const diagnostics: unknown[] = [];
      expect(
        serializeDocument(cloned, undefined, {
          bodyAuthority: "canonical",
          onDiagnostic: (value) => diagnostics.push(value),
        }),
      ).not.toBe(source);
      expect(diagnostics).toEqual([
        { type: "sourceReplayMismatch", part: "word/document.xml" },
      ]);
    }
  }
});

test("body replay rejects a modified captured baseline even when current content is unchanged", async () => {
  const document = await parsedSource();
  expect(
    serializeDocument(document, undefined, { bodyAuthority: "canonical" }),
  ).toBe(source);
  const baseline = getDocumentSourceBaseline(document);
  if (baseline.type !== "captured") throw new Error("Missing source baseline");
  baseline.body.content.pop();
  const diagnostics: unknown[] = [];
  const xml = serializeDocument(document, undefined, {
    bodyAuthority: "canonical",
    onDiagnostic: (value) => diagnostics.push(value),
  });
  expect(xml).not.toBe(source);
  expect(diagnostics).toEqual([
    { type: "sourceReplayMismatch", part: "word/document.xml" },
  ]);
});

test("unchanged replay retains the block and document cardinality refusal checks", async () => {
  for (const xml of [
    source.replace("</q:document>", "<q:body/></q:document>"),
    source.replace("<q:body>", "<q:background/><q:body>"),
    source.replace("</q:body>", "<q:p/></q:body>"),
  ]) {
    const document = await parsedSource();
    captureDocumentSourceBaseline(document, { xml, stylesXml: undefined });
    const diagnostics: unknown[] = [];
    expect(
      serializeDocument(document, undefined, {
        bodyAuthority: "canonical",
        onDiagnostic: (value) => diagnostics.push(value),
      }),
    ).not.toBe(xml);
    expect(diagnostics).toEqual([
      { type: "sourceReplayMismatch", part: "word/document.xml" },
    ]);
  }
});

test("model authority serializes independently of captured canonical replay state", async () => {
  const document = await parsedSource();
  const diagnostics: unknown[] = [];
  const modelXml = serializeDocument(document, undefined, {
    bodyAuthority: "model",
    onDiagnostic: (value) => diagnostics.push(value),
  });
  expect(modelXml).not.toBe(source);
  expect(serializeDocument(document)).toBe(modelXml);
  const baseline = getDocumentSourceBaseline(document);
  if (baseline.type !== "captured") throw new Error("Missing source baseline");
  baseline.body.content.pop();
  expect(
    serializeDocument(document, undefined, {
      onDiagnostic: (value) => diagnostics.push(value),
    }),
  ).toBe(modelXml);
  const saved = await repackDocx(document);
  const xml = await (
    await ZipArchive.read(saved)
  )
    .entry("word/document.xml")
    ?.text();
  expect(xml).toBe(
    serializeDocument(document, readRootNamespaceBindings(source)),
  );
  expect(diagnostics).toEqual([]);
});

test.each(["removed", "renamed"] as const)(
  "parsed styles remain captured when the main part is %s",
  async (disposition) => {
    const zip = await ZipArchive.read(
      await createDocx(createSimpleDocument([{ text: "seed" }])),
    );
    const xml = await zip.entry("word/document.xml")?.text();
    if (xml === undefined) throw new Error("Expected the main document part");
    zip.delete("word/document.xml");
    if (disposition === "renamed") zip.set("word/renamed-document.xml", xml);
    const parsed = await parseDocx(
      (await zip.generate({ compression: "store" })).buffer,
      {
        preloadFonts: false,
      },
    );
    expect(getDocumentSourceBaseline(parsed)).toEqual({ type: "missing" });
    const captured = getDocumentSourceStyles(parsed);
    expect(captured.type).toBe("captured");
    if (captured.type !== "captured")
      throw new Error("Expected captured styles without body XML");
    expect(captured.styles).toEqual(parsed.package.styles);
    expect(Object.isFrozen(captured.styles)).toBe(true);
    const again = getDocumentSourceStyles(parsed);
    if (again.type !== "captured") throw new Error("Expected the same capture");
    expect(again.styles).toBe(captured.styles);
  },
);

test("a part read with its byte order mark still replays the body the reader captured without it", async () => {
  const zip = await ZipArchive.read(
    await createDocx(createSimpleDocument([{ text: "seed" }])),
  );
  zip.set("word/document.xml", `﻿${source}`);
  const document = await parseDocx(
    (await zip.generate({ compression: "store" })).buffer,
  );
  const paragraph = document.package.document.content.at(1);
  if (paragraph?.type !== "paragraph") throw new Error("Missing paragraph");
  paragraph.content = [
    { type: "run", content: [{ type: "text", text: "after" }] },
  ];
  const diagnostics: string[] = [];
  const xml = serializeDocument(document, readRootNamespaceBindings(source), {
    bodyAuthority: "canonical",
    // The part as the save reads it, byte order mark kept.
    xml: `﻿${source}`,
    onDiagnostic: ({ type }) => diagnostics.push(type),
  });
  expect(diagnostics).toEqual([]);
  expect(xml).toContain(untouched);
  expect(xml).toContain("<!-- authored gap -->\t");
  expect(xml).toContain("after");
});

test("a paragraph whose computed list marker moved on keeps its source", async () => {
  // An edit elsewhere in its list renumbers it: the marker its numbering
  // computes changes, the paragraph does not, and no save writes the marker.
  const document = cloneDocumentWithParagraphPropertySources(
    await parsedSource(),
  );
  const [renumbered, edited] = document.package.document.content;
  if (renumbered?.type !== "paragraph" || edited?.type !== "paragraph")
    throw new Error("Missing paragraph");
  renumbered.listRendering = {
    marker: "2.",
    level: 0,
    numId: 1,
    isBullet: false,
  };
  edited.content = [
    { type: "run", content: [{ type: "text", text: "after" }] },
  ];
  const xml = serializeDocument(document, undefined, {
    bodyAuthority: "canonical",
  });
  expect(xml).toContain(untouched);
});
