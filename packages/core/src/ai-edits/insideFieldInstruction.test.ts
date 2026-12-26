/**
 * A field can open in one paragraph and reach its result in a later one. What
 * stands between is its instruction, which shows nothing, so an edit goes
 * outside it or is refused, and never leaves text a reader cannot see.
 */
import { describe, expect, test } from "bun:test";

import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import {
  AFTER,
  CODE,
  CODE_ONLY,
  FIRST,
  LAST,
  mark,
  packageOf,
  paragraph,
  SPANNING,
  text,
} from "./__fixtures__/spanningField";
import { FolioDocxReviewer } from "./headless";

const MODES = ["direct", "tracked-changes"] as const;

/** Applies one operation and reads the document again, its changes accepted. */
const outcomeOf = async (
  body: string,
  mode: (typeof MODES)[number],
  operation: FolioDocumentOperation,
) => {
  const reviewer = await FolioDocxReviewer.fromBuffer(await packageOf(body));
  const { applied, skipped } = reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode,
      operations: [operation],
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  if (mode === "tracked-changes") reviewer.acceptAll();
  const reopened = await FolioDocxReviewer.fromBuffer(
    await reviewer.toBuffer(),
  );
  return {
    applied: applied.length,
    skipped: skipped.map(({ reason, message }) => ({ reason, message })),
    texts: reopened.getContent().map((block) => block.text),
  };
};

const ORIGINAL = ["Before", "", "yes after", "Last"];
const refused = (first: string, last: string) => ({
  applied: 0,
  skipped: [
    {
      reason: "insideFieldInstruction",
      message: expect.stringMatching(new RegExp(`${first}.*${last}`, "u")),
    },
  ],
});

describe.each(MODES)("a field over several paragraphs, %s", (mode) => {
  test.each<{ name: string; operation: FolioDocumentOperation }>([
    {
      name: "a paragraph after its first",
      operation: {
        id: "add",
        type: "insertAfterBlock",
        blockId: FIRST,
        text: "Added",
      },
    },
    {
      name: "a paragraph before its last",
      operation: {
        id: "add",
        type: "insertBeforeBlock",
        blockId: LAST,
        text: "Added",
      },
    },
    {
      name: "a table after its first paragraph",
      operation: {
        id: "add",
        type: "insertTable",
        blockId: FIRST,
        position: "after",
        rows: [["Added"]],
      },
    },
    {
      name: "a separator joining a paragraph of code to the next",
      operation: {
        id: "add",
        type: "mergeBlockWithNext",
        blockId: CODE_ONLY,
        separator: "; ",
      },
    },
  ])("refuses $name and names the field", async ({ operation }) => {
    const outcome = await outcomeOf(SPANNING, mode, operation);
    expect(outcome).toMatchObject(refused(FIRST, LAST));
    expect(outcome.texts).toEqual(ORIGINAL);
  });

  test.each<{
    name: string;
    operation: FolioDocumentOperation;
    texts: string[];
  }>([
    {
      name: "a paragraph before the field",
      operation: {
        id: "add",
        type: "insertBeforeBlock",
        blockId: FIRST,
        text: "Added",
      },
      texts: ["Added", ...ORIGINAL],
    },
    {
      name: "a paragraph after the field",
      operation: {
        id: "add",
        type: "insertAfterBlock",
        blockId: LAST,
        text: "Added",
      },
      texts: ["Before", "", "yes after", "Added", "Last"],
    },
    {
      name: "text at the visible end of its first paragraph",
      operation: {
        id: "add",
        type: "replaceInBlock",
        blockId: FIRST,
        find: "Before",
        replace: "Before and more",
      },
      texts: ["Before and more", "", "yes after", "Last"],
    },
    {
      name: "a separator joining its first paragraphs, before the field",
      operation: {
        id: "add",
        type: "mergeBlockWithNext",
        blockId: FIRST,
        separator: "; ",
      },
      texts: ["Before; ", "yes after", "Last"],
    },
    {
      name: "text in its result",
      operation: {
        id: "add",
        type: "replaceInBlock",
        blockId: LAST,
        find: "yes",
        replace: "yes indeed",
      },
      texts: ["Before", "", "yes indeed after", "Last"],
    },
  ])("takes $name", async ({ operation, texts }) => {
    expect(await outcomeOf(SPANNING, mode, operation)).toEqual({
      applied: 1,
      skipped: [],
      texts,
    });
  });

  test("a table of contents stays editable in its result", async () => {
    const contents =
      paragraph(
        FIRST,
        mark("begin") + CODE + mark("separate") + text("One\t1"),
      ) +
      paragraph(CODE_ONLY, text("Two\t2")) +
      paragraph(LAST, mark("end"));
    const outcome = await outcomeOf(contents, mode, {
      id: "add",
      type: "insertAfterBlock",
      blockId: FIRST,
      text: "Added",
    });
    expect(outcome).toMatchObject({ applied: 1, skipped: [] });
    expect(outcome.texts).toContain("Added");
  });

  test("the result of a field nested in an instruction is refused too", async () => {
    const nested =
      paragraph(FIRST, text("Before") + mark("begin") + CODE) +
      paragraph(
        CODE_ONLY,
        mark("begin") + CODE + mark("separate") + text("1"),
      ) +
      paragraph(
        LAST,
        mark("end") + CODE + mark("separate") + text("yes") + mark("end"),
      );
    expect(
      await outcomeOf(nested, mode, {
        id: "add",
        type: "insertAfterBlock",
        blockId: CODE_ONLY,
        text: "Added",
      }),
    ).toMatchObject(refused(FIRST, LAST));
  });

  test("a field nothing closes leaves the rest of the document editable", async () => {
    const unclosed =
      paragraph(FIRST, text("Before") + mark("begin") + CODE) +
      paragraph(AFTER, text("Last"));
    expect(
      await outcomeOf(unclosed, mode, {
        id: "add",
        type: "insertAfterBlock",
        blockId: AFTER,
        text: "Added",
      }),
    ).toMatchObject({ applied: 1, skipped: [] });
  });
});

/** Text another program left in an instruction, with a suggestion beside it. */
const HIDDEN =
  paragraph(FIRST, text("Before") + mark("begin") + CODE) +
  paragraph(
    CODE_ONLY,
    `${text("hidden")}<w:ins w:id="7" w:author="A">${text("more")}</w:ins><w:del w:id="8" w:author="A"><w:r><w:delText>gone</w:delText></w:r></w:del>`,
  ) +
  paragraph(LAST, mark("separate") + text("yes") + mark("end"));

test.each(["acceptAll", "rejectAll"] as const)(
  "%s decides a suggestion that came inside an instruction",
  async (decide) => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await packageOf(HIDDEN),
    );
    reviewer[decide]();
    expect(reviewer.getChanges()).toEqual([]);
  },
);

test("a paragraph that came inside an instruction can be taken out and put back", async () => {
  const reviewer = await FolioDocxReviewer.fromBuffer(await packageOf(HIDDEN));
  reviewer.acceptAll();
  const before = reviewer.getContent().map((block) => block.text);
  const { applied, skipped, undoHandle } = reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "direct",
      operations: [{ id: "take", type: "deleteBlock", blockId: CODE_ONLY }],
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  expect(skipped).toEqual([]);
  expect(applied).toHaveLength(1);
  if (undoHandle === null) throw new Error("Expected an undo handle");
  expect(reviewer.getContent()).toHaveLength(before.length - 1);
  reviewer.undoDocumentOperations(undoHandle);
  expect(reviewer.getContent().map((block) => block.text)).toEqual(before);
});
