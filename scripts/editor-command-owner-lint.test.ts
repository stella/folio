import { expect, setDefaultTimeout, test } from "bun:test";
import path from "node:path";

import { runLintFixtures } from "../test/lint-fixtures";
import { subprocessTestTimeout } from "../test/subprocess";

setDefaultTimeout(subprocessTestTimeout(5));
const MARKER = "folio-editor-commands(command-owner-boundary)";
const lintFixture = (fixture: string, marker = MARKER) => {
  const result = runLintFixtures(
    path.join("test/__fixtures__/editor-commands", fixture),
  );
  const output = `${result.stdout}${result.stderr}`;
  expect(output).not.toContain("Failed to load");
  expect(output).not.toContain("Failed to parse");
  return output.split(marker).length - 1;
};

test("editor command owner lint covers adapter dispatch and view owner registration", () => {
  expect(
    lintFixture("invalid/packages/react/src/components/DocxEditor.tsx"),
  ).toBe(4);
  expect(
    lintFixture("invalid/packages/vue/src/composables/useFormattingActions.ts"),
  ).toBe(1);
  expect(lintFixture("invalid/packages/vue/src/components/Toolbar.vue")).toBe(
    1,
  );
  expect(
    lintFixture("valid/packages/react/src/components/DocxEditor.tsx"),
  ).toBe(0);
  expect(
    lintFixture("valid/packages/core/src/controller/hiddenEditorManager.ts"),
  ).toBe(0);
  expect(
    lintFixture("valid/packages/core/src/controller/noteEditorManager.ts"),
  ).toBe(0);
  // The story editor hands its owners to the manager mounting its view.
  expect(
    lintFixture("invalid/packages/core/src/controller/canonicalStoryEditor.ts"),
  ).toBe(1);
});

test("adapters change node attrs only through core owners", () => {
  const marker = "folio-editor-commands(node-markup-owner)";
  expect(
    lintFixture(
      "invalid/packages/react/src/paged-editor/PagedEditor.tsx",
      marker,
    ),
  ).toBe(2);
  expect(
    lintFixture(
      "invalid/packages/vue/src/composables/useTableResize.ts",
      marker,
    ),
  ).toBe(1);
  expect(
    lintFixture(
      "invalid/packages/vue/src/composables/useImageActions.ts",
      marker,
    ),
  ).toBe(2);
  expect(
    lintFixture(
      "valid/packages/react/src/paged-editor/PagedEditor.tsx",
      marker,
    ),
  ).toBe(0);
});

test("a transaction that may change the document reaches a view only through its owner", () => {
  const marker = "folio-editor-commands(document-edit-owner)";
  expect(
    lintFixture(
      "invalid/packages/core/src/prosemirror/documentEditSites.ts",
      marker,
    ),
  ).toBe(6);
  expect(
    lintFixture(
      "valid/packages/vue/src/composables/useSelectionSites.ts",
      marker,
    ),
  ).toBe(0);
});
