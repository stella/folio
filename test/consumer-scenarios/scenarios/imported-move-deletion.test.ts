import assert from "node:assert/strict";
import { test } from "node:test";

import {
  IMPORTED_MOVE_FIXTURE,
  importedMoveDocument,
  openReviewer,
} from "../support/documents.ts";
import { runFlowFile, vacuousSteps } from "../support/fuzz.ts";

// Ordinary tracked-operation fixtures did not generate imported move pairs.
// Exercise both endpoints on every run, with the existing accept/reject oracle.
for (const [endpoint, blockId] of [
  ["source", "@1"],
  ["destination", "@3"],
] as const) {
  test(`deleteBlock over an imported move ${endpoint}`, async () => {
    const result = await runFlowFile({
      version: 1,
      kind: "random",
      generation: "targeted",
      fixture: IMPORTED_MOVE_FIXTURE,
      mode: "direct",
      seed: 10357178,
      steps: [
        {
          action: "core batch",
          seed: 2849829543,
          operations: [{ type: "deleteBlock", blockId }],
          atomic: true,
        },
      ],
    });
    assert.deepEqual(vacuousSteps(result), []);
  });
}

test("rejecting a merge also rejects numbering redirected past a bookmark", async () => {
  const reviewer = await openReviewer(await importedMoveDocument());
  for (const [id, blockId] of [
    ["remove-move", "5E88C024"],
    ["remove-closing", "483CD5EB"],
  ] as const) {
    const result = reviewer.applyDocumentOperations(
      {
        version: 1,
        mode: "tracked-changes",
        operations: [{ id, type: "deleteBlock", blockId }],
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    assert.equal(result.applied.length, 1);
  }
  const joined = reviewer.applyDocumentOperations(
    {
      version: 1,
      mode: "tracked-changes",
      operations: [
        {
          id: "join",
          type: "mergeBlockWithNext",
          blockId: "412DDC7F",
          mergedParagraphProperties: {
            numbering: { kind: "newList", format: "numbered" },
          },
        },
      ],
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  assert.equal(joined.applied.length, 1);
  const revision = joined.applied.at(0)?.revisionId;
  assert.ok(revision !== undefined);
  const properties = () =>
    reviewer
      .toDocument()
      .package.document.content.find(
        (block) => block.type === "paragraph" && block.paraId === "483CD5EB",
      );
  const joinedProperties = properties();
  assert.equal(joinedProperties?.type, "paragraph");
  assert.equal(joinedProperties.formatting?.numPr?.kind, "reference");
  assert.equal(joinedProperties.propertyChanges?.at(0)?.resolvesWith, revision);
  assert.equal(reviewer.rejectChange(revision), true);
  const restored = properties();
  assert.equal(restored?.type, "paragraph");
  assert.equal(restored.formatting?.numPr, undefined);
  assert.equal(restored.propertyChanges, undefined);
});
