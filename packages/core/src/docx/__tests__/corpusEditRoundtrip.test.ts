/**
 * Every corpus fixture must survive a real document mutation, save, and reopen.
 * The inserted paragraph proves the model changed; byte comparisons prove that
 * package parts unrelated to the body edit were preserved.
 */

import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import { readdirSync, readFileSync } from "node:fs";
import path from "node:path";
import type { Node as ProseMirrorNode } from "prosemirror-model";
import { EditorState } from "prosemirror-state";

import { ZipArchive } from "@stll/docx-core/zip";

import { itemAt } from "../../../../../test/itemAt";
import { requireNodeType } from "../../../../../test/schemaTypes";
import { fromProseDoc } from "../../prosemirror/conversion/fromProseDoc";
import { toProseDoc } from "../../prosemirror/conversion/toProseDoc";
import { parseDocx } from "../parser";
import { repackDocx } from "../rezip";
import { withParagraphIds } from "./paragraphIds";

const FIXTURES_DIR = path.join(import.meta.dir, "__fixtures__", "corpus");
const REGRESSION_FIXTURES_DIR = path.join(
  import.meta.dir,
  "__fixtures__",
  "regressions",
);
const VISUAL_FIXTURES_DIR = path.resolve(
  import.meta.dir,
  "../../../../../tests/visual/fixtures",
);
const EDIT_MARKER_PREFIX = "Folio corpus edit: ";
const BODY_PART = "word/document.xml";
const REVIEW_MARK_TYPES = new Set(["comment", "deletion", "insertion"]);

const FIXTURE_FILES = readdirSync(FIXTURES_DIR)
  .filter((name) => name.endsWith(".docx"))
  .sort();

type ReadFixtureOptions = {
  directory?: string;
  filename: string;
};

/**
 * A fixture with an id on every paragraph, as the editor's ingest reads it: a
 * save adds ids only to paragraphs the edit adds, so every part the edit does
 * not reach stays byte for byte.
 */
const readFixture = ({
  directory = FIXTURES_DIR,
  filename,
}: ReadFixtureOptions): Promise<ArrayBuffer> =>
  withParagraphIds(readFileSync(path.join(directory, filename)));

const packageFileNames = (zip: ZipArchive): string[] => zip.paths().toSorted();

type ExpectUnrelatedPartsPreservedOptions = {
  importedBytes: ArrayBuffer;
  savedBytes: ArrayBuffer;
};

const expectUnrelatedPartsPreserved = async ({
  importedBytes,
  savedBytes,
}: ExpectUnrelatedPartsPreservedOptions): Promise<void> => {
  const [originalZip, savedZip] = await Promise.all([
    ZipArchive.read(importedBytes),
    ZipArchive.read(savedBytes),
  ]);
  const originalNames = packageFileNames(originalZip);
  expect(packageFileNames(savedZip)).toEqual(originalNames);

  for (const filename of originalNames) {
    if (filename === BODY_PART) {
      continue;
    }

    const originalFile = originalZip.entry(filename);
    const savedFile = savedZip.entry(filename);
    if (!originalFile || !savedFile) {
      throw new Error(`Expected package part is missing: ${filename}`);
    }

    const [originalPart, savedPart] = await Promise.all([
      originalFile.bytes(),
      savedFile.bytes(),
    ]);
    expect(savedPart).toEqual(originalPart);
  }
};

type TextMatch = {
  from: number;
  node: ProseMirrorNode;
  parent: ProseMirrorNode | null;
};

const findUniqueText = (doc: ProseMirrorNode, text: string): TextMatch => {
  const matches: TextMatch[] = [];

  doc.descendants((node, from, parent) => {
    if (node.isText && node.text === text) {
      matches.push({ from, node, parent });
    }
  });

  if (matches.length !== 1) {
    panic(`Expected one text node matching "${text}", found ${matches.length}`);
  }

  return matches[0];
};

type ReplaceUniqueTextOptions = {
  doc: ProseMirrorNode;
  text: string;
  replacement: string;
};

const replaceUniqueText = ({
  doc,
  text,
  replacement,
}: ReplaceUniqueTextOptions): ProseMirrorNode => {
  const match = findUniqueText(doc, text);
  const replacementNode = doc.type.schema.text(replacement, match.node.marks);
  const state = EditorState.create({ doc });
  return state.apply(
    state.tr.replaceWith(
      match.from,
      match.from + match.node.nodeSize,
      replacementNode,
    ),
  ).doc;
};

type EditFixtureTextOptions = {
  directory?: string;
  filename: string;
  text: string;
  replacement: string;
};

const editFixtureText = async ({
  directory,
  filename,
  text,
  replacement,
}: EditFixtureTextOptions) => {
  const originalBytes = await readFixture({ directory, filename });
  const parsed = await parseDocx(originalBytes);
  if (!parsed.originalBuffer) panic("parser must retain the imported package");
  const originalPm = toProseDoc(parsed);
  const editedPm = replaceUniqueText({
    doc: originalPm,
    text,
    replacement,
  });
  const savedBytes = await repackDocx(
    fromProseDoc(editedPm, parsed, { stylesheetSource: { type: "package" } }),
    {
      updateModifiedDate: false,
    },
  );
  const reopened = await parseDocx(savedBytes);

  return {
    importedBytes: parsed.originalBuffer,
    originalComments: parsed.package.document.comments ?? [],
    originalPm,
    originalSectionProperties:
      parsed.package.document.sections?.map(({ properties }) => properties) ??
      [],
    savedBytes,
    reopenedPm: toProseDoc(reopened),
    reopenedComments: reopened.package.document.comments ?? [],
    reopenedSectionProperties:
      reopened.package.document.sections?.map(({ properties }) => properties) ??
      [],
  };
};

const nodesOfType = (doc: ProseMirrorNode, type: string): ProseMirrorNode[] => {
  const matches: ProseMirrorNode[] = [];
  doc.descendants((node) => {
    if (node.type.name === type) {
      matches.push(node);
    }
  });
  return matches;
};

const sectionBreakProperties = (doc: ProseMirrorNode): unknown[] => {
  const properties: unknown[] = [];
  doc.forEach((node) => {
    const sectionProperties = node.attrs["_sectionProperties"];
    if (sectionProperties !== null && sectionProperties !== undefined) {
      properties.push(sectionProperties);
    }
  });
  return properties;
};

type ReviewMarkSnapshot = {
  attrs: Readonly<Record<string, unknown>>;
  text: string;
  type: string;
};

const reviewMarkSnapshots = (doc: ProseMirrorNode): ReviewMarkSnapshot[] => {
  const snapshots: ReviewMarkSnapshot[] = [];
  doc.descendants((node) => {
    if (!node.isText || node.text === null) {
      return;
    }

    for (const mark of node.marks) {
      if (REVIEW_MARK_TYPES.has(mark.type.name)) {
        snapshots.push({
          attrs: mark.attrs,
          text: node.text,
          type: mark.type.name,
        });
      }
    }
  });
  return snapshots;
};

describe("corpus edit/save/reopen", () => {
  test("corpus fixtures are present", () => {
    expect(FIXTURE_FILES.length).toBeGreaterThan(0);
  });

  test.each(FIXTURE_FILES)(
    "preserves package content after a body edit (%s)",
    async (filename) => {
      const originalBytes = await readFixture({ filename });
      const parsed = await parseDocx(originalBytes);
      if (!parsed.originalBuffer)
        panic("parser must retain the imported package");
      const originalPm = toProseDoc(parsed);
      const marker = `${EDIT_MARKER_PREFIX}${filename}`;
      const markerParagraph = requireNodeType(
        originalPm.type.schema,
        "paragraph",
      ).create(null, originalPm.type.schema.text(marker));
      const state = EditorState.create({ doc: originalPm });
      const editedPm = state.apply(
        state.tr.insert(state.doc.content.size, markerParagraph),
      ).doc;
      const savedBytes = await repackDocx(
        fromProseDoc(editedPm, parsed, {
          stylesheetSource: { type: "package" },
        }),
        {
          updateModifiedDate: false,
        },
      );
      const reopenedPm = toProseDoc(await parseDocx(savedBytes));

      expect(reopenedPm.textContent).toBe(`${originalPm.textContent}${marker}`);
      expect(reopenedPm.childCount).toBe(originalPm.childCount + 1);
      await expectUnrelatedPartsPreserved({
        importedBytes: parsed.originalBuffer,
        savedBytes,
      });
    },
  );
});

describe("structured corpus edits", () => {
  test("edits text inside a table cell", async () => {
    const result = await editFixtureText({
      filename: "upstream-with-tables.docx",
      text: "B2",
      replacement: "B2 edited",
    });
    const tables = nodesOfType(result.reopenedPm, "table");

    expect(tables).toHaveLength(1);
    expect(itemAt(tables, 0).textContent).toContain("B2 edited");
    expect(nodesOfType(tables[0], "tableRow")).toHaveLength(3);
    expect(nodesOfType(tables[0], "tableCell")).toHaveLength(9);
    await expectUnrelatedPartsPreserved(result);
  });

  test("preserves bold formatting on edited text", async () => {
    const result = await editFixtureText({
      filename: "upstream-styled-content.docx",
      text: "Bold text. ",
      replacement: "Bold text edited. ",
    });
    const match = findUniqueText(result.reopenedPm, "Bold text edited. ");

    expect(match.node.marks.map((mark) => mark.type.name)).toContain("bold");
    await expectUnrelatedPartsPreserved(result);
  });

  test("preserves the paragraph style on edited heading text", async () => {
    const result = await editFixtureText({
      filename: "upstream-complex-styles.docx",
      text: "Heading 1",
      replacement: "Heading 1 edited",
    });
    const match = findUniqueText(result.reopenedPm, "Heading 1 edited");

    expect(match.parent?.attrs["styleId"]).toBe("Heading1");
    await expectUnrelatedPartsPreserved(result);
  });

  test("preserves a section boundary after editing adjacent text", async () => {
    const result = await editFixtureText({
      directory: REGRESSION_FIXTURES_DIR,
      filename: "repack-paragraph-sectpr.docx",
      text: "Možnosti odstoupení objednatele od objednávky:",
      replacement: "Možnosti odstoupení objednatele od objednávky: upraveno",
    });
    const originalSections = sectionBreakProperties(result.originalPm);

    expect(originalSections).toHaveLength(1);
    expect(sectionBreakProperties(result.reopenedPm)).toEqual(originalSections);
    expect(result.originalSectionProperties).toHaveLength(2);
    expect(result.reopenedSectionProperties).toEqual(
      result.originalSectionProperties,
    );
    findUniqueText(
      result.reopenedPm,
      "Možnosti odstoupení objednatele od objednávky: upraveno",
    );
    await expectUnrelatedPartsPreserved(result);
  });

  test("preserves drawings and section geometry after a text edit", async () => {
    const result = await editFixtureText({
      directory: REGRESSION_FIXTURES_DIR,
      filename: "repack-image-count.docx",
      text: "2026-PU-036",
      replacement: "2026-PU-036A",
    });
    const originalSections = sectionBreakProperties(result.originalPm);

    expect(nodesOfType(result.originalPm, "image")).toHaveLength(43);
    expect(nodesOfType(result.reopenedPm, "image")).toHaveLength(43);
    expect(originalSections).toHaveLength(7);
    expect(sectionBreakProperties(result.reopenedPm)).toEqual(originalSections);
    expect(result.originalSectionProperties).toHaveLength(8);
    expect(result.reopenedSectionProperties).toEqual(
      result.originalSectionProperties,
    );
    findUniqueText(result.reopenedPm, "2026-PU-036A");
    await expectUnrelatedPartsPreserved(result);
  });

  test("preserves comments and revisions after an unrelated text edit", async () => {
    const result = await editFixtureText({
      directory: VISUAL_FIXTURES_DIR,
      filename: "docx-editor-demo.docx",
      text: "Project Charter & Contributor Agreement",
      replacement: "Project Charter & Contributor Agreement updated",
    });
    const originalReviewMarks = reviewMarkSnapshots(result.originalPm);

    expect(
      originalReviewMarks.filter(({ type }) => type === "comment"),
    ).toHaveLength(1);
    expect(
      originalReviewMarks.filter(({ type }) => type === "deletion"),
    ).toHaveLength(3);
    expect(
      originalReviewMarks.filter(({ type }) => type === "insertion"),
    ).toHaveLength(3);
    expect(reviewMarkSnapshots(result.reopenedPm)).toEqual(originalReviewMarks);
    expect(result.originalComments).toHaveLength(5);
    expect(result.reopenedComments).toEqual(result.originalComments);
    findUniqueText(
      result.reopenedPm,
      "Project Charter & Contributor Agreement updated",
    );
    await expectUnrelatedPartsPreserved(result);
  });

  test("preserves a comment range wrapper after editing its content", async () => {
    const result = await editFixtureText({
      filename: "extraspec-commentrange-sibling.docx",
      text: "Inside commented sdt.",
      replacement: "Inside edited commented sdt.",
    });
    const originalWrappers = nodesOfType(result.originalPm, "blockSdt");
    const reopenedWrappers = nodesOfType(result.reopenedPm, "blockSdt");

    expect(originalWrappers).toHaveLength(1);
    expect(reopenedWrappers).toHaveLength(1);
    expect(itemAt(reopenedWrappers, 0).attrs).toEqual(
      itemAt(originalWrappers, 0).attrs,
    );
    expect(itemAt(reopenedWrappers, 0).textContent).toBe(
      "Inside edited commented sdt.",
    );
    await expectUnrelatedPartsPreserved(result);
  });
});
