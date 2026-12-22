import { describe, expect, test } from "bun:test";

import { createBuiltInStyleIndex } from "../docx/builtInStyles";
import { parseDocx } from "../docx/parser";
import { createDocx } from "../docx/rezip";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import { schema } from "../prosemirror/schema";
import {
  HEADING_COLLECTOR_DOCUMENT,
  HEADING_COLLECTOR_RUN_IN_DOCUMENT,
  HEADING_COLLECTOR_STYLES,
} from "./fixtures/headingCollector.synthetic";
import { createHeadingCollectorOoxmlFixture } from "./fixtures/headingCollectorOoxml";
import { collectHeadings } from "./headingCollector";

describe("document outline collection", () => {
  test("uses the first formatted run as the title and handles empty paragraphs", () => {
    const styles = createBuiltInStyleIndex(HEADING_COLLECTOR_STYLES);
    const headings = collectHeadings(HEADING_COLLECTOR_RUN_IN_DOCUMENT, styles);

    expect(headings.map(({ text, level }) => [text, level])).toEqual([
      ["Article 7. Scope", 0],
      ["Single run remains the fallback title", 1],
      ["Visible fallback after an empty formatted span", 0],
      ["Underlined title and more", 1],
      ["Bold run", 0],
      ["Italic run-in title", 1],
    ]);
  });

  test("collects heading semantics without inferring headings from numbering or typography", () => {
    const styles = createBuiltInStyleIndex(HEADING_COLLECTOR_STYLES);
    const headings = collectHeadings(HEADING_COLLECTOR_DOCUMENT, styles);

    expect(headings).toHaveLength(66);
    expect(
      headings.slice(0, 64).map(({ text, level }) => [text, level]),
    ).toEqual(
      Array.from({ length: 64 }, (_, index) => [
        `Section ${index + 1}: General provisions governing synthetic agreements and related obligations`,
        index % 2 === 0 ? 0 : 1,
      ]),
    );
    expect(headings.slice(64).map(({ text, level }) => [text, level])).toEqual([
      ["Inherited clause heading", 1],
      ["Explicit outline", 2],
    ]);
    const headingTexts = headings.map(({ text }) => text);
    expect(headingTexts).not.toContain("Numbered list item at level 0");
    expect(headingTexts).not.toContain("Numbered list item at level 1");
    expect(headingTexts).not.toContain("Numbered list item at level 2");
    expect(headingTexts).not.toContain(
      '"Synthetic Term" means a term used only by this synthetic document fixture.',
    );
    expect(headingTexts).not.toContain("PLAIN BOLD CAPS");
    expect(headingTexts).not.toContain(
      "The parties agree that this ordinary clause remains body text.",
    );
    expect(headingTexts).not.toContain("Body override");
    expect(headingTexts).not.toContain(
      "Inherited heading overridden to body text",
    );
  });
});

test("a heading keeps its id when text above it moves its position", () => {
  const styles = createBuiltInStyleIndex(HEADING_COLLECTOR_STYLES);
  const heading = (paraId: string | null, text: string) =>
    schema.node("paragraph", { styleId: "Heading1", paraId }, [
      schema.text(text),
    ]);
  const body = (text: string) =>
    schema.node("paragraph", { styleId: "Normal" }, [schema.text(text)]);
  const before = collectHeadings(
    schema.node("doc", null, [
      heading("1A2B3C4D", "First"),
      body("Body"),
      heading("1A2B3C4D", "Copied id"),
      heading(null, "No id"),
    ]),
    styles,
  );
  const after = collectHeadings(
    schema.node("doc", null, [
      heading("1A2B3C4D", "First"),
      body("Body with more text typed into it"),
      heading("1A2B3C4D", "Copied id"),
      heading(null, "No id"),
    ]),
    styles,
  );

  expect(before.map(({ id }) => id)).toEqual([
    "1A2B3C4D",
    `pos-${String(before[1]?.pmPos)}`,
    `pos-${String(before[2]?.pmPos)}`,
  ]);
  // Only the paraId-backed heading is position-independent.
  expect(after.at(0)?.id).toBe(before.at(0)?.id);
  expect(after.at(1)?.pmPos).not.toBe(before.at(1)?.pmPos);
});

test("a numbering-level outline is preserved without promoting its paragraph", async () => {
  const document = await parseDocx(await createHeadingCollectorOoxmlFixture(), {
    preloadFonts: false,
  });
  const numberingOutline = document.package.numbering?.abstractNums
    .flatMap(({ levels }) => levels)
    .find(({ ilvl }) => ilvl === 0)?.pPr?.outlineLevel;
  expect(numberingOutline).toEqual({ kind: "heading", level: 2 });

  const paragraphs = document.package.document.content.filter(
    (block) => block.type === "paragraph",
  );
  const numberedBody = paragraphs.find(({ content }) =>
    content.some(
      (item) =>
        item.type === "run" &&
        item.content.some(
          (part) =>
            part.type === "text" &&
            part.text === "Numbered body with numbering-only outline level",
        ),
    ),
  );
  expect(numberedBody?.formatting?.outlineLevel).toBeUndefined();

  const styles = createBuiltInStyleIndex(document.package.styles?.styles ?? []);
  const headings = collectHeadings(toProseDoc(document), styles);
  expect(headings.map(({ text, level }) => [text, level])).toEqual([
    ["Real Heading 1", 0],
    ["Real Heading 2", 1],
    ["Inherited Heading", 1],
    ["Direct paragraph outline", 3],
  ]);

  const reopened = await parseDocx(await createDocx(document), {
    preloadFonts: false,
  });
  const reopenedOutline = reopened.package.numbering?.abstractNums
    .flatMap(({ levels }) => levels)
    .find(({ ilvl }) => ilvl === 0)?.pPr?.outlineLevel;
  expect(reopenedOutline).toEqual(numberingOutline);
});

test("incremental collectHeadings matches fresh uncached walk across edits, inserts, deletes, tables and duplicate paraIds", () => {
  const styles = createBuiltInStyleIndex([
    { styleId: "Heading1", name: "heading 1", type: "paragraph" },
    { styleId: "Heading2", name: "heading 2", type: "paragraph" },
  ]);
  const freshStyles = () =>
    createBuiltInStyleIndex([
      { styleId: "Heading1", name: "heading 1", type: "paragraph" },
      { styleId: "Heading2", name: "heading 2", type: "paragraph" },
    ]);

  const h1 = schema.node("paragraph", { styleId: "Heading1", paraId: "0001" }, [
    schema.text("Section One"),
  ]);
  const body1 = schema.node("paragraph", { paraId: "0002" }, [
    schema.text("Ordinary paragraph one."),
  ]);
  const tableWithHeading = schema.node("table", null, [
    schema.node("tableRow", null, [
      schema.node("tableCell", null, [
        schema.node("paragraph", { styleId: "Heading2", paraId: "0001" }, [
          schema.text("Duplicate ID Heading In Cell"),
        ]),
      ]),
    ]),
  ]);
  const body2 = schema.node("paragraph", { paraId: "0003" }, [
    schema.text("Ordinary paragraph two."),
  ]);
  const h2 = schema.node(
    "paragraph",
    { outlineLevel: { kind: "heading", level: 1 }, paraId: "0004" },
    [schema.text("Section Two")],
  );

  const docs = [
    schema.node("doc", null, [h1, body1, tableWithHeading, body2, h2]),
    // Edit non-heading paragraph (same block count, shifted positions after)
    schema.node("doc", null, [
      h1,
      schema.node("paragraph", { paraId: "0002" }, [
        schema.text("Ordinary paragraph one with extra words."),
      ]),
      tableWithHeading,
      body2,
      h2,
    ]),
    // Edit heading text
    schema.node("doc", null, [
      schema.node("paragraph", { styleId: "Heading1", paraId: "0001" }, [
        schema.text("Section One Renamed"),
      ]),
      body1,
      tableWithHeading,
      body2,
      h2,
    ]),
    // Insert a new heading block
    schema.node("doc", null, [
      h1,
      body1,
      schema.node("paragraph", { styleId: "Heading2", paraId: "0005" }, [
        schema.text("Inserted Heading"),
      ]),
      tableWithHeading,
      body2,
      h2,
    ]),
    // Delete the first heading (so duplicate paraId in table now owns "0001")
    schema.node("doc", null, [body1, tableWithHeading, body2, h2]),
    // Document with zero headings
    schema.node("doc", null, [body1, body2]),
    // Edit in zero-heading document
    schema.node("doc", null, [
      body1,
      schema.node("paragraph", { paraId: "0003" }, [schema.text("Edited")]),
    ]),
  ];

  for (const doc of docs) {
    expect(collectHeadings(doc, styles)).toEqual(
      collectHeadings(doc, freshStyles()),
    );
  }
});
