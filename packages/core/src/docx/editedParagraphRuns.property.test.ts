/**
 * An edit to one run of a paragraph leaves the markup of its other runs as
 * the package held it: the reviewer changed one word, not the paragraph.
 */
import { expect, test } from "bun:test";
import * as fc from "fast-check";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { FolioDocxReviewer } from "../ai-edits/headless";
import { createEmptyDocument } from "../utils/createDocument";
import { withSourceCommentReferenceRuns } from "./commentReferenceRuns";
import { createDocx } from "./rezip";

const DOCUMENT_PART = "word/document.xml";
const EDITED = "alpha";
const WORD = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

const sourcePackage = async (): Promise<ArrayBuffer> => {
  const template = createEmptyDocument();
  return await createDocx({
    ...template,
    package: {
      ...template.package,
      document: {
        ...template.package.document,
        content: [
          {
            type: "paragraph",
            paraId: "00000001",
            content: [
              { type: "commentRangeStart", id: 1 },
              { type: "run", content: [{ type: "text", text: "RUNS" }] },
              { type: "commentRangeEnd", id: 1 },
              { type: "commentReference", id: 1 },
            ],
          },
          { type: "paragraph", paraId: "00000002", content: [] },
        ],
        comments: [
          {
            id: 1,
            author: "A",
            date: "2026-01-02T03:04:05Z",
            content: [
              {
                type: "paragraph",
                content: [
                  { type: "run", content: [{ type: "text", text: "Note" }] },
                ],
              },
            ],
          },
        ],
      },
    },
  });
};

const PROPERTIES = [
  "",
  '<w:rPr><w:rStyle w:val="Odkaznakoment"/></w:rPr>',
  '<w:rPr><w:rStyle w:val="Odkaznakoment"/><w:lang w:val="cs-CZ"/></w:rPr>',
  '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:b/><w:sz w:val="16"/></w:rPr>',
] as const;
const PAYLOADS = [
  "<w:t>beta</w:t>",
  '<w:t xml:space="preserve"> gamma </w:t>',
  "<w:tab/>",
  "<w:br/>",
  "<w:noBreakHyphen/>",
  '<w:sym w:font="Wingdings" w:char="F0E0"/>',
] as const;

/** Each run has a revision id of its own: like neighbours merge on a rewrite. */
const runsArbitrary = (firstRsid: number) =>
  fc
    .array(
      fc.tuple(fc.constantFrom(...PROPERTIES), fc.constantFrom(...PAYLOADS)),
      { maxLength: 3 },
    )
    .map((runs) =>
      runs.map(
        ([properties, payload], index) =>
          `<w:r w:rsidR="00AB12${String(firstRsid + index)}">${properties}${payload}</w:r>`,
      ),
    );

const referenceArbitrary = fc
  .tuple(
    fc.constantFrom("", ' w:rsidR="00AB12CD"', ' w:rsidRPr="00AB12CE"'),
    fc.constantFrom(...PROPERTIES),
  )
  .map(
    ([attributes, properties]) =>
      `<w:r${attributes}>${properties}<w:commentReference w:id="1"/></w:r>`,
  );

type EditOptions = {
  mode: "direct" | "tracked-changes";
  /** Whether the edit also adds a paragraph, which repacks the package. */
  structure: "kept" | "changed";
};

/** The document part after one edit and save, and after another of each. */
const editedParts = async (
  source: ArrayBuffer,
  { mode, structure }: EditOptions,
): Promise<string[]> => {
  const reviewer = await FolioDocxReviewer.fromBuffer(source, {
    author: "Reviewer",
  });
  const parts: string[] = [];
  for (const suffix of ["s", "n"]) {
    const { skipped } = reviewer.applyDocumentOperations(
      {
        version: 1,
        mode,
        operations: [
          {
            id: "1",
            type: "replaceInBlock",
            blockId: "00000001",
            find: EDITED,
            replace: `${EDITED}${suffix}`,
          },
          ...(structure === "changed"
            ? [
                {
                  id: "2",
                  type: "insertAfterBlock" as const,
                  blockId: "00000002",
                  text: "Added.",
                },
              ]
            : []),
        ],
      },
      { undefinedReferences: "refuse" },
    );
    expect(skipped).toStrictEqual([]);
    // oxlint-disable-next-line no-await-in-loop -- the second edit follows the first save
    const zip = await ZipArchive.read(await reviewer.toBuffer());
    // oxlint-disable-next-line no-await-in-loop -- see above
    parts.push((await zip.entry(DOCUMENT_PART)?.text()) ?? "");
  }
  return parts;
};

test(
  "an edit keeps the markup of every other run in its paragraph",
  async () => {
    const template = await sourcePackage();
    await assertProperty(
      fc.property(
        runsArbitrary(10),
        referenceArbitrary,
        runsArbitrary(20),
        fc.record<EditOptions>({
          mode: fc.constantFrom("direct", "tracked-changes"),
          structure: fc.constantFrom("kept", "changed"),
        }),
        async (before, reference, after, options) => {
          const zip = await ZipArchive.read(template);
          const xml = (await zip.entry(DOCUMENT_PART)?.text()) ?? "";
          const content =
            `<w:commentRangeStart w:id="1"/><w:r><w:t>${EDITED}</w:t></w:r>` +
            `${before.join("")}<w:commentRangeEnd w:id="1"/>${reference}${after.join("")}`;
          zip.set(
            DOCUMENT_PART,
            xml.replace(
              /<w:commentRangeStart.*<w:commentReference w:id="1"\/><\/w:r>/su,
              content,
            ),
          );
          for (const saved of await editedParts(
            (await zip.generate()).buffer,
            options,
          ))
            expect(
              [...before, reference, ...after].map(
                (run) => saved.split(run).length,
              ),
            ).toStrictEqual([...before, reference, ...after].map(() => 2));
        },
      ),
      {
        id: "an edit keeps the markup of its paragraph's other runs",
        numRuns: 60,
      },
    );
  },
  propertyTestTimeout(60_000),
);

const REFERENCE =
  '<w:r w:rsidR="00AB12CD"><w:rPr><w:rStyle w:val="Odkaznakoment"/></w:rPr><w:commentReference w:id="1"/></w:r>';

const rewrittenPart = async (
  source: ArrayBuffer,
  path: string,
  rewrite: (xml: string) => string,
): Promise<ArrayBuffer> => {
  const zip = await ZipArchive.read(source);
  zip.set(path, rewrite((await zip.entry(path)?.text()) ?? ""));
  return (await zip.generate()).buffer;
};

const withReference = (source: ArrayBuffer, run: string) =>
  rewrittenPart(source, DOCUMENT_PART, (xml) =>
    xml.replace(
      /<w:r>(?:(?!<w:r>).)*<w:commentReference w:id="1"\/><\/w:r>/su,
      run,
    ),
  );

test.each([
  ["author", /w:author="A"/u, 'w:author="B"'],
  ["date", /w:date="[^"]*"/u, 'w:date="2026-05-06T07:08:09Z"'],
])(
  "a comment with the id but another %s keeps the run it was given",
  async (_, held, other) => {
    const source = await withReference(await sourcePackage(), REFERENCE);
    const saved = await sourcePackage();
    const reused = await rewrittenPart(saved, "word/comments.xml", (xml) =>
      xml.replace(held, other),
    );
    const partOf = async (buffer: ArrayBuffer) =>
      await (await ZipArchive.read(buffer)).entry(DOCUMENT_PART)?.text();
    expect(
      await partOf(await withSourceCommentReferenceRuns(saved, source)),
    ).toContain(REFERENCE);
    expect(
      await partOf(await withSourceCommentReferenceRuns(reused, source)),
    ).toBe(await partOf(reused));
  },
);

test.each([
  [
    "another namespace",
    '<w:r><w:rPr><w14:ligatures xmlns:w14="urn:x" w14:val="all"/></w:rPr><w:commentReference w:id="1"/></w:r>',
  ],
  [
    "a change of its own properties",
    '<w:r><w:rPr><w:b/><w:rPrChange w:id="9" w:author="A"><w:rPr/></w:rPrChange></w:rPr><w:commentReference w:id="1"/></w:r>',
  ],
  [
    "a default namespace",
    `<r xmlns="${WORD}"><commentReference w:id="1"/></r>`,
  ],
])("a run with %s is not taken", async (_, run) => {
  const saved = await sourcePackage();
  const source = await withReference(saved, run);
  expect(await withSourceCommentReferenceRuns(saved, source)).toBe(saved);
});

test("a part that binds the prefix otherwise takes no run", async () => {
  const saved = await sourcePackage();
  const source = await rewrittenPart(
    await withReference(saved, REFERENCE),
    DOCUMENT_PART,
    (xml) =>
      xml.replaceAll(WORD, "http://purl.oclc.org/ooxml/wordprocessingml/main"),
  );
  expect(await withSourceCommentReferenceRuns(saved, source)).toBe(saved);
});

test("of two references to a comment neither run is taken", async () => {
  const source = await withReference(
    await sourcePackage(),
    `<w:r><w:t>x</w:t><w:commentReference w:id="1"/></w:r>${REFERENCE}`,
  );
  const saved = await sourcePackage();
  expect(await withSourceCommentReferenceRuns(saved, source)).toBe(saved);
});

test("a damaged part the document does not name leaves the save as it is", async () => {
  const payload = "folio-damaged-part";
  const zip = await ZipArchive.read(
    await withReference(await sourcePackage(), REFERENCE),
  );
  zip.set("word/header99.xml", payload);
  const { buffer } = await zip.generate({ compression: "store" });
  const bytes = new Uint8Array(buffer);
  const at = Buffer.from(buffer).indexOf(payload);
  bytes[at] = (bytes[at] ?? 0) ^ 0xff;

  const saved = await withSourceCommentReferenceRuns(
    await sourcePackage(),
    buffer,
  );
  expect(
    await (await ZipArchive.read(saved)).entry(DOCUMENT_PART)?.text(),
  ).toContain(REFERENCE);
});
