import { panic } from "better-result";
import { describe, expect, test } from "bun:test";

import { assertExactModel } from "../../../../../test/exactModel";
import type { Document, Paragraph, Run } from "../../model/document";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import {
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  type ResolveRevisionOp,
  REVISION_DECISIONS,
} from "../types";

const { ACCEPT, REJECT } = REVISION_DECISIONS;

const run = (text: string): Run => ({
  type: "run",
  content: [{ type: "text", text }],
});

const info = (id: number, author: string, date: string) => ({
  id,
  author,
  date,
});

const resolveOp = (
  decision: ResolveRevisionOp["decision"],
  revisionIds: readonly number[],
): ResolveRevisionOp => ({
  type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
  story: OP_STORIES.MAIN,
  decision,
  revisionIds: [...revisionIds],
});

const paragraphText = (document: Document): string => {
  const block = document.package.document.content.at(0);
  if (block?.type !== "paragraph") panic("Expected a paragraph.");
  const readInline = (nodes: Paragraph["content"]): string =>
    nodes
      .map((node) => {
        if (node.type === "run") {
          return node.content
            .map((part) => (part.type === "text" ? part.text : ""))
            .join("");
        }
        if (node.type === "insertion" || node.type === "deletion")
          return readInline(node.content);
        return "";
      })
      .join("");
  return readInline(block.content);
};

const documentWith = (content: Paragraph["content"]): Document => ({
  package: {
    document: {
      content: [
        {
          type: "paragraph",
          paraId: "10000001",
          content,
        },
      ],
    },
  },
});

const applyAndCheckUndo = (document: Document, op: ResolveRevisionOp) => {
  const before = structuredClone(document);
  const applied = applyDocumentOp(document, op).unwrap();
  assertExactModel(document, before);
  const undone = applyDocumentOps(applied.document, applied.inverse).unwrap();
  assertExactModel(undone.document, document);
  return applied.document;
};

describe("kept join handover beside a plain insertion without resolutionJoins", () => {
  test.each(["before", "after"] as const)(
    "rejecting a deletion beside a merge-plain-runs insertion and a plain insertion (%s side)",
    (side) => {
      const deletion = {
        type: "deletion" as const,
        info: info(1, "Reviewer", "2026-01-10T10:00:00Z"),
        resolutionJoins: { before: 2, after: 2, remove: 2 },
        content: [run("old")],
      };
      const trackedInsertion = {
        type: "insertion" as const,
        info: info(2, "Reviewer", "2026-01-10T10:00:00Z"),
        resolutionJoins: {
          before: 0,
          after: 0,
          remove: 0,
          acceptance: "merge-plain-runs" as const,
        },
        content: [run("new")],
      };
      // An insertion authored outside folio carries no resolutionJoins.
      const plainInsertion = {
        type: "insertion" as const,
        info: info(3, "External", "2026-01-11T10:00:00Z"),
        content: [run("ext")],
      };

      const content =
        side === "before"
          ? [run("A "), deletion, trackedInsertion, plainInsertion, run(" B")]
          : [run("A "), plainInsertion, trackedInsertion, deletion, run(" B")];
      const document = documentWith(content);

      const afterRejectDeletion = applyAndCheckUndo(
        document,
        resolveOp(REJECT, [1]),
      );
      const afterRejectTracked = applyAndCheckUndo(
        afterRejectDeletion,
        resolveOp(REJECT, [2]),
      );
      const afterAcceptPlain = applyAndCheckUndo(
        afterRejectTracked,
        resolveOp(ACCEPT, [3]),
      );
      expect(paragraphText(afterAcceptPlain)).toBe(
        side === "before" ? "A oldext B" : "A extold B",
      );

      // Resolving the deletion and tracked insertion together produces the same result.
      const together = applyAndCheckUndo(document, resolveOp(REJECT, [1, 2]));
      const togetherFinal = applyAndCheckUndo(together, resolveOp(ACCEPT, [3]));
      expect(paragraphText(togetherFinal)).toBe(
        side === "before" ? "A oldext B" : "A extold B",
      );
      assertExactModel(afterAcceptPlain, togetherFinal);
    },
  );

  test("rejecting a split replacement when a plain insertion sits between its two halves", () => {
    const document = documentWith([
      run("A "),
      {
        type: "deletion",
        info: info(1, "Reviewer", "2026-01-10T10:00:00Z"),
        resolutionJoins: { before: 2, after: 2, remove: 2 },
        content: [run("old")],
      },
      {
        type: "insertion",
        info: info(2, "Reviewer", "2026-01-10T10:00:00Z"),
        resolutionJoins: {
          before: 0,
          after: 0,
          remove: 0,
          acceptance: "merge-plain-runs",
        },
        content: [run("ne")],
      },
      {
        type: "insertion",
        info: info(3, "External", "2026-01-11T10:00:00Z"),
        content: [run("X")],
      },
      {
        type: "insertion",
        info: info(4, "Reviewer", "2026-01-10T10:00:00Z"),
        resolutionJoins: {
          before: 0,
          after: 0,
          remove: 0,
          acceptance: "merge-plain-runs",
        },
        content: [run("w")],
      },
      run(" B"),
    ]);

    const afterDel = applyAndCheckUndo(document, resolveOp(REJECT, [1]));
    const afterFirstHalf = applyAndCheckUndo(afterDel, resolveOp(REJECT, [2]));
    const afterSecondHalf = applyAndCheckUndo(
      afterFirstHalf,
      resolveOp(REJECT, [4]),
    );
    const finalDoc = applyAndCheckUndo(afterSecondHalf, resolveOp(ACCEPT, [3]));
    expect(paragraphText(finalDoc)).toBe("A oldX B");

    const batchFirst = applyAndCheckUndo(document, resolveOp(REJECT, [1, 2]));
    const batchSecond = applyAndCheckUndo(batchFirst, resolveOp(REJECT, [4]));
    const batchFinal = applyAndCheckUndo(batchSecond, resolveOp(ACCEPT, [3]));
    expect(paragraphText(batchFinal)).toBe("A oldX B");
    assertExactModel(finalDoc, batchFinal);
  });
});
