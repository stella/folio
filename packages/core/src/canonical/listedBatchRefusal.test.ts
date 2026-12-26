/**
 * An operation whose result the session cannot show or stage is refused
 * alone, as a separate call is: the operations listed before and after it
 * stay (docs/document-operation-batches.md).
 */

import { afterEach, describe, expect, spyOn, test } from "bun:test";

import { expectBatchEqualsReplay } from "../__tests__/batchEqualsReplay";
import { FolioDocxReviewer } from "../ai-edits/headless";
import type { FolioDocumentOperation } from "../document-operations";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import * as conversion from "../prosemirror/conversion/toProseDoc";
import * as validation from "../prosemirror/validation";

/** Words the session is made to refuse. */
const REFUSED = "Unshowable";

const spies: { mockRestore: () => void }[] = [];
afterEach(() => {
  for (const spy of spies.splice(0)) spy.mockRestore();
});

/** The words are found only when a result is staged: drafts are not validated. */
const refuseStaging = () => {
  const own = validation.assertValidProseMirrorDocumentKeeping;
  spies.push(
    spyOn(
      validation,
      "assertValidProseMirrorDocumentKeeping",
    ).mockImplementation((document, message, validated) => {
      if (document.textContent.includes(REFUSED)) throw new Error(message);
      return own(document, message, validated);
    }),
  );
};

/** No document with the words can be shown, drafts included. */
const refuseProjection = () => {
  const { patchProseDocWindow, projectProseDoc, toProseDoc } = conversion;
  const refuse = (document: unknown) => {
    if (JSON.stringify(document).includes(REFUSED))
      throw new Error("The document cannot be shown.");
  };
  spies.push(
    spyOn(conversion, "toProseDoc").mockImplementation((document, options) => {
      refuse(document.package.document);
      return toProseDoc(document, options);
    }),
    spyOn(conversion, "projectProseDoc").mockImplementation(
      (document, options) => {
        refuse(document.package.document);
        return projectProseDoc(document, options);
      },
    ),
    spyOn(conversion, "patchProseDocWindow").mockImplementation((options) => {
      refuse(options.document.package.document);
      return patchProseDocWindow(options);
    }),
  );
};

describe.each([
  ["staging", refuseStaging],
  ["projection", refuseProjection],
] as const)("a result refused at its %s", (_name, refuse) => {
  test.each(["tracked-changes", "direct", "suggested"] as const)(
    "leaves the other operations of a %s batch",
    async (mode) => {
      const bytes = await createDocx(
        fromMarkdown("First.\n\nSecond.\n\nThird.\n\nFourth."),
      );
      const reader = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
        session: "canonical",
      });
      const [first, second, third] = reader.snapshot().blocks;
      if (first === undefined || second === undefined || third === undefined)
        throw new Error("Expected three paragraphs");
      const operations: FolioDocumentOperation[] = [
        { id: "a", type: "replaceBlock", blockId: first.id, text: "One." },
        {
          id: "b",
          type: "insertAfterBlock",
          blockId: second.id,
          text: `${REFUSED}.`,
        },
        { id: "c", type: "insertAfterBlock", blockId: third.id, text: "New." },
      ];
      refuse();
      for (const listed of [operations, operations.slice(0, 2)]) {
        const { batchResult } = await expectBatchEqualsReplay({
          bytes,
          mode,
          operations: listed,
        });
        expect(batchResult.applied.map(({ id }) => id)).toEqual(
          listed.flatMap(({ id }) => (id === "b" ? [] : [id])),
        );
      }
      const { batchResult } = await expectBatchEqualsReplay({
        bytes,
        mode,
        operations,
        atomic: true,
      });
      expect(batchResult.applied).toEqual([]);
    },
  );
});
