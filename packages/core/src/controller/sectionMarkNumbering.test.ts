/**
 * A numbered paragraph that holds only its section mark shows no number and
 * is not counted, in every reader of list numbers; once it holds text it is
 * numbered again.
 */

import { Result } from "better-result";
import { describe, expect, test } from "bun:test";
import { Fragment, type Node as PMNode } from "prosemirror-model";
import { EditorState } from "prosemirror-state";

import { paragraphNumberingReference } from "@stll/docx-core/model";

import { buildRawPackage, SECTION } from "../__tests__/documentShapes";
import { FolioDocxReviewer } from "../ai-edits/headless";
import { createFolioAIEditSnapshot } from "../ai-edits/snapshot";
import { normalizeCanonicalListRendering } from "../canonical/canonicalListRendering";
import { compareDocx } from "../compare/compare";
import { getCachedNumberingMap } from "../docx/numberingParser";
import { parseDocx } from "../docx/parser";
import { createDocx } from "../docx/rezip";
import { holdsOnlySectionMark } from "../docx/sectionMarkNumbering";
import { analyzeDocxBlocks } from "../docx/server/templatePlan/blocks";
import { toFlowBlocks } from "../layout-bridge/convert/toFlowBlocks";
import { newContext } from "../markdown/internals";
import { renderParagraph } from "../markdown/renderParagraph";
import { fromProseDoc } from "../prosemirror/conversion/fromProseDoc";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import { createListLabelCounter } from "../prosemirror/listLabels";
import { createListCounterState } from "../prosemirror/listMarker";
import { resolveNumberedRefFields } from "../prosemirror/numberedRefFields";
import { schema } from "../prosemirror/schema";
import type { Document, Paragraph } from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";

const NUMBERING = {
  nums: [{ numId: 1, abstractNumId: 1 }],
  abstractNums: [
    {
      abstractNumId: 1,
      levels: [
        { ilvl: 0, numFmt: "decimal" as const, start: 1, lvlText: "%1." },
      ],
    },
  ],
};

const numberedWith = (
  content: Paragraph["content"],
  sectionEnd = false,
): Paragraph => ({
  type: "paragraph",
  formatting: { numPr: paragraphNumberingReference({ numId: 1, ilvl: 0 }) },
  content,
  ...(sectionEnd ? { sectionProperties: { sectionStart: "nextPage" } } : {}),
});

const numbered = (text: string | null, sectionEnd = false): Paragraph => ({
  type: "paragraph",
  formatting: { numPr: paragraphNumberingReference({ numId: 1, ilvl: 0 }) },
  content:
    text === null ? [] : [{ type: "run", content: [{ type: "text", text }] }],
  ...(sectionEnd ? { sectionProperties: { sectionStart: "nextPage" } } : {}),
});

const documentOf = (content: Paragraph[]): Document => ({
  package: { document: { content }, numbering: NUMBERING },
});

/** The labels each reader gives the paragraphs, in order, without the blanks. */
const readerLabels = async (source: Document) => {
  const shown = (labels: readonly (string | null | undefined)[]): string[] =>
    labels.filter((label): label is string => typeof label === "string");
  const packed = await createDocx(source);
  const parsed = await parseDocx(packed, {
    detectVariables: false,
    preloadFonts: false,
  });
  const modelLabels = (document: Document) =>
    document.package.document.content.map((block) =>
      block.type === "paragraph" && !holdsOnlySectionMark(block)
        ? block.listRendering?.marker
        : undefined,
    );
  const manifest = await analyzeDocxBlocks(new Uint8Array(packed));
  if (Result.isError(manifest)) throw manifest.error;
  const pm = toProseDoc(parsed);
  const converted = fromProseDoc(pm, parsed, {
    stylesheetSource: { type: "package" },
  });
  const ctx = newContext({}, parsed.package.styles);
  ctx.nextListLabel = createListLabelCounter(getCachedNumberingMap(NUMBERING));
  const markdown = converted.package.document.content.flatMap((block) => {
    if (block.type !== "paragraph") return [];
    const label = /^(?<label>\d+\.) /u.exec(
      renderParagraph(ctx, converted.package, block, "flow").trimStart(),
    )?.groups?.["label"];
    return [label];
  });
  return {
    parser: shown(modelLabels(parsed)),
    canonical: shown(
      modelLabels(normalizeCanonicalListRendering(parsed).document),
    ),
    blockManifest: shown(manifest.value.blocks.map(({ label }) => label)),
    layout: shown(
      toFlowBlocks(pm).map((block) =>
        block.kind === "paragraph" ? block.attrs?.listMarker : undefined,
      ),
    ),
    snapshot: shown(
      createFolioAIEditSnapshot(pm).blocks.map((block) =>
        block.kind === "diagnostic" ? undefined : block.displayLabel,
      ),
    ),
    markdown: shown(markdown),
  };
};

const everyReader = (labels: string[]) => ({
  parser: labels,
  canonical: labels,
  blockManifest: labels,
  layout: labels,
  snapshot: labels,
  markdown: labels,
});

describe("a numbered paragraph that holds only its section mark", () => {
  test("shows no number and leaves the count to the next paragraph", async () => {
    expect(
      await readerLabels(
        documentOf([numbered("One"), numbered(null, true), numbered("Two")]),
      ),
    ).toEqual(everyReader(["1.", "2."]));
  });

  test("is numbered once it holds text", async () => {
    expect(
      await readerLabels(
        documentOf([
          numbered("One"),
          numbered("Between", true),
          numbered("Two"),
        ]),
      ),
    ).toEqual(everyReader(["1.", "2.", "3."]));
  });

  test("leaves a numbered reference to a later paragraph its own number", () => {
    const pm = toProseDoc(
      documentOf([numbered("One"), numbered(null, true), numbered("Two")]),
    );
    const field = schema.node("field", {
      fieldType: "REF",
      instruction: "REF later \\n",
      displayText: "",
    });
    const last = pm.child(pm.childCount - 1);
    const referenced = last.type.create(
      { ...last.attrs, bookmarks: [{ id: 7, name: "later" }] },
      last.content.append(Fragment.from(field)),
      last.marks,
    );
    const doc = pm.type.create(pm.attrs, [
      ...Array.from({ length: pm.childCount - 1 }, (_, index) =>
        pm.child(index),
      ),
      referenced,
    ]);

    expect(
      resolveNumberedRefFields(doc, {
        listCounterState: createListCounterState(),
        originalListCounterState: createListCounterState(),
      }).get(field),
    ).toBe("2");
  });

  test("holds no content when its runs hold only zero-length text, bare or linked", async () => {
    const emptyRun = {
      type: "run" as const,
      content: [{ type: "text" as const, text: "" }],
    };
    expect(
      holdsOnlySectionMark(
        numberedWith(
          [
            emptyRun,
            { type: "hyperlink", anchor: "target", children: [emptyRun] },
          ],
          true,
        ),
      ),
    ).toBe(true);
    expect(
      await readerLabels(
        documentOf([
          numbered("One"),
          numberedWith([emptyRun], true),
          numbered("Two"),
        ]),
      ),
    ).toEqual(everyReader(["1.", "2."]));
  });

  test("is counted by every reader while it holds a bookmark", async () => {
    expect(
      await readerLabels(
        documentOf([
          numbered("One"),
          numberedWith(
            [
              { type: "bookmarkStart", id: 3, name: "chapter" },
              { type: "bookmarkEnd", id: 3 },
            ],
            true,
          ),
          numbered("Two"),
        ]),
      ),
    ).toEqual({
      ...everyReader(["1.", "2.", "3."]),
      // The label of a paragraph with no text has no text after it to match.
      markdown: ["1.", "3."],
    });
  });

  test("is not counted in the block manifest whether an inserted mark is kept or accepted", async () => {
    const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const CT = "application/vnd.openxmlformats-officedocument.wordprocessingml";
    const numPr = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
    const textParagraph = (text: string) =>
      `<w:p><w:pPr>${numPr}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
    const packed = await buildRawPackage({
      body:
        textParagraph("One") +
        `<w:p><w:pPr>${numPr}<w:rPr><w:ins w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:rPr>${SECTION()}</w:pPr></w:p>` +
        textParagraph("Two") +
        SECTION(),
      styles: null,
      parts: [
        {
          path: "word/numbering.xml",
          contentType: `${CT}.numbering+xml`,
          relationshipType: "numbering",
          relationshipId: "rIdNumbering",
          body: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>`,
        },
      ],
    });
    const labelsIn = async (trackedChanges: "keep" | undefined) => {
      const manifest = await analyzeDocxBlocks(
        packed,
        trackedChanges === undefined ? {} : { trackedChanges },
      );
      if (Result.isError(manifest)) throw manifest.error;
      return manifest.value.blocks.flatMap(({ label }) =>
        typeof label === "string" ? [label] : [],
      );
    };

    expect(await labelsIn("keep")).toEqual(["1.", "2."]);
    expect(await labelsIn(undefined)).toEqual(["1.", "2."]);
  });

  test("brings the list it states into a comparison that numbers it", async () => {
    const sectionMark = (numId?: number): Paragraph => ({
      type: "paragraph",
      paraId: "22222222",
      textId: "22222222",
      ...(numId === undefined
        ? {}
        : {
            formatting: {
              numPr: paragraphNumberingReference({ numId, ilvl: 0 }),
            },
          }),
      content: [],
      sectionProperties: { sectionStart: "nextPage" },
    });
    const version = (withList: boolean) => {
      const document = createEmptyDocument();
      document.package.document.content = [
        {
          type: "paragraph",
          paraId: "11111111",
          textId: "11111111",
          content: [
            { type: "run", content: [{ type: "text", text: "Anchor." }] },
          ],
        },
        sectionMark(withList ? 5 : undefined),
      ];
      if (numbered)
        document.package.numbering = {
          ...NUMBERING,
          nums: [{ numId: 5, abstractNumId: 1 }],
        };
      return createDocx(document);
    };

    const result = await compareDocx(
      await version(false),
      await version(true),
      {
        author: "compare",
        timestamp: "2026-09-13T00:00:00.000Z",
      },
    );
    if (result.isErr()) throw result.error;
    const accepting = await FolioDocxReviewer.fromBuffer(result.value.buffer);
    accepting.acceptAll();
    const stated = accepting
      .snapshot()
      .blocks.flatMap((block) =>
        block.kind !== "diagnostic" &&
        block.statedNumbering.kind === "reference"
          ? [block.statedNumbering.numId]
          : [],
      );
    const defined = new Set(
      accepting.readNumberingDefinitions().map(({ numId }) => numId),
    );

    expect(stated).toHaveLength(1);
    expect(stated.every((numId) => defined.has(numId))).toBe(true);
  });

  test("takes its number when text is typed into it and gives it up when the text goes", () => {
    const layoutLabels = (doc: PMNode) =>
      toFlowBlocks(doc).flatMap((block) =>
        block.kind === "paragraph" && block.attrs?.listMarker !== undefined
          ? [block.attrs.listMarker]
          : [],
      );
    const doc = toProseDoc(
      documentOf([numbered("One"), numbered(null, true), numbered("Two")]),
    );
    const inside = doc.child(0).nodeSize + 1;
    const typed = EditorState.create({ doc }).tr.insertText("Mid", inside).doc;
    const cleared = EditorState.create({ doc: typed }).tr.delete(
      inside,
      inside + "Mid".length,
    ).doc;

    expect(layoutLabels(typed)).toEqual(["1.", "2.", "3."]);
    expect(layoutLabels(cleared)).toEqual(["1.", "2."]);
  });
});
