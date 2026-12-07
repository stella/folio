/**
 * A numbered paragraph that holds only its section mark shows no number and
 * is not counted, in every reader of list numbers; once it holds text it is
 * numbered again.
 */

import { Result } from "better-result";
import { describe, expect, test } from "bun:test";
import { Fragment } from "prosemirror-model";

import { paragraphNumberingReference } from "@stll/docx-core/model";

import { createFolioAIEditSnapshot } from "../ai-edits/snapshot";
import { normalizeCanonicalListRendering } from "../canonical/canonicalListRendering";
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
});
