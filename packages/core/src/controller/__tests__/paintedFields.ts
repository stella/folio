/** What the page shows for a document's fields, and what updating them saves. */

import { panic } from "better-result";
import { spyOn } from "bun:test";

import { applyDocumentOps } from "@stll/docx-core/ops";

import { itemAt } from "../../../../../test/itemAt";
import { updateFieldOps } from "../../canonical/updateFields";
import { parseFieldInstruction } from "../../docx/fieldParser";
import { evaluateField } from "../../fields/evaluateField";
import { environmentFieldClock } from "../../fields/fieldClock";
import * as fieldResolution from "../../fields/resolveFieldValues";
import { collectFieldRuns } from "../../layout-engine/fieldRuns";
import type { FieldRun, FlowBlock } from "../../layout-engine/types";
import { toProseDoc } from "../../prosemirror/conversion/toProseDoc";
import { fieldsByParagraph } from "../../prosemirror/numberedRefFields";
import type { BlockContent, Document } from "../../types/document";
import {
  createFreshRenderRig,
  type LayoutArtifactsView,
} from "./freshRenderHarness";

export type PaintedFields = {
  /**
   * What the page shows for each field, a box after what draws it. A field in
   * a repeated header row: what its first copy shows.
   */
  readonly texts: string[];
  /**
   * Whether the page's last two rounds gave the fields the same values. Where a
   * value's width moves its own field to another page and back, none do, and
   * the page keeps the values of the layout before its own.
   */
  readonly settled: boolean;
  readonly artifacts: LayoutArtifactsView;
  readonly positions: ReadonlyMap<string, number>;
};

export const paintFields = (document: Document): PaintedFields => {
  const resolved = spyOn(fieldResolution, "resolveFieldValues");
  try {
    const doc = toProseDoc(document);
    const rig = createFreshRenderRig({
      initialDoc: doc,
      leadingFrame: true,
      ext: null,
    });
    const artifacts = rig.committedArtifacts();
    if (!artifacts?.layout) return panic("no layout was committed");
    const rounds = resolved.mock.results.flatMap((result) =>
      result.type === "return" ? [result.value] : [],
    );
    const { values } = itemAt(rounds, -1);
    const before = rounds.at(-2);
    const settled =
      before === undefined ||
      fieldResolution.fieldValuesEqual(before.values, values);
    const positions = new Map<string, number>();
    doc.descendants((node, position) => {
      const id: unknown = node.attrs["paraId"];
      if (typeof id === "string") positions.set(id, position);
    });
    const texts = artifacts.blocks.flatMap((block) => {
      const fields: FieldRun[] = [];
      collectFieldRuns(block, fields);
      return fields.map((field) => {
        const value = values.get(field.pmStart ?? -1);
        switch (value?.type) {
          case "fixed":
            return value.text;
          case "perPage":
            return firstCopyText(block, field, artifacts);
          default:
            return field.fallback ?? "";
        }
      });
    });
    return { texts, settled, artifacts, positions };
  } finally {
    resolved.mockRestore();
  }
};

/** Read off the first page whose fragment of the table has the field's row. */
const firstCopyText = (
  block: FlowBlock,
  field: FieldRun,
  { layout }: LayoutArtifactsView,
): string => {
  if (block.kind !== "table") return panic("only a table row repeats");
  const row = block.rows.findIndex(({ cells }) => {
    const fields: FieldRun[] = [];
    for (const cell of cells) {
      for (const child of cell.blocks) collectFieldRuns(child, fields);
    }
    return fields.includes(field);
  });
  const page =
    layout.pages.find(({ fragments }) =>
      fragments.some(
        (fragment) =>
          fragment.kind === "table" &&
          fragment.blockId === block.id &&
          fragment.fromRow <= row &&
          row < fragment.toRow,
      ),
    ) ?? panic("no page shows the field's row");
  return evaluateField(parseFieldInstruction(field.instruction ?? ""), {
    pageNumber: page.logicalNumber,
    totalPages: layout.pages.length,
    sectionPages: layout.pages.filter(
      ({ sectionIndex }) => sectionIndex === page.sectionIndex,
    ).length,
    bookmarkPages: new Map(),
    bookmarkText: new Map(),
    seqValues: new Map(),
    clock: environmentFieldClock(),
  });
};

export const updateFields = (
  document: Document,
  { artifacts, positions }: PaintedFields,
): Document => {
  const ops = updateFieldOps({
    document,
    lease: undefined,
    laidOutFlow: artifacts,
    getParagraphPmStart: (paraId) => positions.get(paraId),
    fieldsByParagraph: fieldsByParagraph(toProseDoc(document)),
    clock: environmentFieldClock(),
  });
  const applied = applyDocumentOps(document, ops ?? panic("no revision ids"));
  if (applied.isErr()) throw applied.error;
  return applied.value.document;
};

/** The saved result of each field, a box after what draws it. */
export const savedResults = (blocks: readonly BlockContent[]): string[] =>
  blocks.flatMap((block): string[] => {
    if (block.type === "table") {
      return block.rows.flatMap(({ cells }) =>
        cells.flatMap(({ content }) => savedResults(content)),
      );
    }
    if (block.type !== "paragraph") return [];
    const own = block.content.flatMap((item) =>
      item.type === "simpleField"
        ? [
            item.content
              .flatMap((child) => (child.type === "run" ? child.content : []))
              .map((child) => (child.type === "text" ? child.text : ""))
              .join(""),
          ]
        : [],
    );
    const boxed = block.content.flatMap((item) =>
      item.type === "run"
        ? item.content.flatMap((child) =>
            child.type === "shape" && child.shape.textBody
              ? savedResults(child.shape.textBody.content)
              : [],
          )
        : [],
    );
    return [...own, ...boxed];
  });
