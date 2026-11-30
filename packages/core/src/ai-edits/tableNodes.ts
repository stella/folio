import type { Mark, Node as PMNode, Schema } from "prosemirror-model";

/**
 * Table nodes an operation inserts: a plain grid of cell texts, or the
 * signature table `insertSignatureTable` places.
 */
import { signatureCellLines } from "@stll/docx-core";

import { cleanTextInlineNodes } from "./clean-text";
import { splitCellParagraphTexts } from "./table-row-column-mutations";
import type { TableStructureRevision } from "./table-template";
import type { FolioAISignatureParty } from "./types";

type BuildTableNodeOptions = {
  schema: Schema;
  rows: readonly (readonly string[])[];
  /** Present in tracked mode: every row is stamped as an insertion. */
  revision?: TableStructureRevision;
};

/**
 * A plain table from a grid of cell texts, `null` when the schema has no
 * tables. In tracked mode every row carries `trIns` and every run inside it
 * carries `w:ins`, which is how the format says "this table is new": there is
 * no whole-table insertion element, only rows that were inserted, and a
 * consumer that reads only run-level revisions keeps the text of a rejected
 * insertion when the row marker stands alone.
 */
export const buildTableNode = ({
  schema,
  rows,
  revision,
}: BuildTableNodeOptions): PMNode | null => {
  const paragraphType = schema.nodes["paragraph"];
  const cellType = schema.nodes["tableCell"];
  const rowType = schema.nodes["tableRow"];
  const tableType = schema.nodes["table"];
  if (
    !paragraphType ||
    !cellType ||
    !rowType ||
    !tableType ||
    rows.length === 0
  ) {
    return null;
  }
  const insertionType = schema.marks["insertion"];
  const marks =
    revision && insertionType
      ? [
          insertionType.create({
            revisionId: revision.revisionId,
            author: revision.author,
            date: revision.date,
            ...(revision.initials != null && { initials: revision.initials }),
            ...(revision.provenance != null && {
              provenance: revision.provenance,
            }),
            ...(revision.suggestionId != null && {
              suggestionId: revision.suggestionId,
            }),
          }),
        ]
      : undefined;
  const rowNodes = rows.map((cells) =>
    rowType.create(
      revision ? { trIns: revision } : null,
      cells.map((text) =>
        cellType.create(
          null,
          splitCellParagraphTexts(text).map((line) =>
            paragraphType.create(
              null,
              line.length > 0
                ? cleanTextInlineNodes({ schema, text: line, marks })
                : null,
            ),
          ),
        ),
      ),
    ),
  );
  return tableType.create(null, rowNodes);
};

type BuildSignatureTableNodeOptions = {
  schema: Schema;
  parties: readonly FolioAISignatureParty[];
};

/**
 * Build a borderless PM table with the paragraphs of docx-core's
 * `signatureCellLines`: one row, one cell per party, so the editor's
 * signature table matches a compiled legal-source signature block.
 *
 * Returns `null` when the editor schema is missing one of the
 * required node types — callers should surface the op as a skip
 * rather than crashing.
 */
export const buildSignatureTableNode = ({
  schema,
  parties,
}: BuildSignatureTableNodeOptions): PMNode | null => {
  const paragraphType = schema.nodes["paragraph"];
  const cellType = schema.nodes["tableCell"];
  const rowType = schema.nodes["tableRow"];
  const tableType = schema.nodes["table"];
  if (!paragraphType || !cellType || !rowType || !tableType) {
    return null;
  }
  const emphasisMark = {
    bold: schema.marks["bold"],
    italic: schema.marks["italic"],
    none: undefined,
  };

  // Cell attrs left to schema defaults: column widths and borders are
  // decided by the table renderer; only the structural shape matters here.
  const cells = parties.map((party) =>
    cellType.create(
      {},
      signatureCellLines(party).map(({ text, styleId, emphasis }) => {
        const mark = emphasisMark[emphasis];
        const marks: Mark[] = mark ? [mark.create()] : [];
        return paragraphType.create(
          { styleId },
          text.length > 0 ? schema.text(text, marks) : null,
        );
      }),
    ),
  );
  return tableType.create({}, rowType.create({}, cells));
};
