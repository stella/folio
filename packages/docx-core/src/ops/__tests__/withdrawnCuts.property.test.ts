import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type {
  Document,
  Paragraph,
  ParagraphContent,
  Run,
} from "../../model/document";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import { normalizeForOps } from "../contract";
import {
  allocateEditorIntentIds,
  compileEditorIntent,
  type EditorIntent,
} from "../editorIntent";
import { childNodes, type InlineNode } from "../leaves";
import { DOCUMENT_OP_TYPES, OP_STORIES, REVISION_DECISIONS } from "../types";

/**
 * Content put into the middle of a record cuts the record in two. Deleting
 * all of it again leaves nothing to decide, so the record must be whole
 * again, with its identity, and two records that were two stay two.
 */

const BLOCK_ID = "00000001";
const AUTHOR = "Reviewer";
const PASTED = "xyz";

type Layer = "control" | "link" | "bidi" | "smartTag" | "customXml";
type Piece = { layers: readonly Layer[]; text: string };

const layer = fc.constantFrom<Layer[]>(
  "control",
  "bidi",
  "smartTag",
  "customXml",
);
/** A link holds text only, so it is the innermost record. */
const layersArbitrary = fc
  .tuple(fc.uniqueArray(layer, { maxLength: 3 }), fc.boolean())
  .map(([outer, link]): Layer[] => (link ? outer.concat("link") : outer));
const pieces = fc.array(
  fc.record({
    layers: layersArbitrary,
    text: fc.constantFrom("ab", "abc"),
  }),
  { minLength: 1, maxLength: 3 },
);

const sourceOf = (drawn: readonly Piece[]): Document => {
  let id = 0;
  const wrapped = (
    [outer, ...inner]: readonly Layer[],
    text: string,
  ): ParagraphContent => {
    const run: Run = { type: "run", content: [{ type: "text", text }] };
    if (outer === undefined) return run;
    if (outer === "link")
      return { type: "hyperlink", anchor: "target", children: [run] };
    id += 1;
    const own = id;
    const content = [wrapped(inner, text)];
    switch (outer) {
      case "control":
        return {
          type: "inlineSdt",
          properties: { sdtType: "richText", id: own, tag: "clause" },
          content,
        };
      case "bidi":
        return {
          type: "inlineWrapper",
          kind: "bidi",
          control: "embedding",
          direction: "ltr",
          content,
        };
      case "smartTag":
      case "customXml":
        return {
          type: "inlineWrapper",
          kind: outer,
          element: "party",
          content,
        };
      default: {
        const exhaustive: never = outer;
        return exhaustive;
      }
    }
  };
  return normalizeForOps({
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: BLOCK_ID,
            content: drawn.map(({ layers, text }) => wrapped(layers, text)),
          },
        ],
      },
    },
  });
};

const paragraphOf = (document: Document): Paragraph => {
  const [paragraph] = document.package.document.content;
  if (paragraph?.type !== "paragraph")
    throw new Error("The document holds one paragraph.");
  return paragraph;
};

/** The records with their text; runs alike side by side read as one. */
const recordsIn = (nodes: readonly InlineNode[]): unknown[] => {
  const out: unknown[] = [];
  for (const node of nodes) {
    if (node.type === "run") {
      const text = node.content
        .map((leaf) => (leaf.type === "text" ? leaf.text : leaf.type))
        .join("");
      const last = out.at(-1);
      if (typeof last === "string") out.splice(-1, 1, last + text);
      else out.push(text);
      continue;
    }
    const children = childNodes(node) ?? [];
    const {
      content: _content,
      children: _children,
      ...own
    } = {
      content: undefined,
      children: undefined,
      ...node,
    };
    out.push({ ...own, inner: recordsIn(children) });
  }
  return out;
};

const textIn = (nodes: readonly InlineNode[]): string =>
  nodes
    .map((node) =>
      node.type === "text" ? node.text : textIn(childNodes(node) ?? []),
    )
    .join("");

const edited = (
  document: Document,
  intent: EditorIntent,
  { tracked, second }: { tracked: boolean; second: number },
): Document => {
  const ids = allocateEditorIntentIds(document, intent).unwrap();
  const { ops } = compileEditorIntent(document, {
    intent,
    mode: tracked
      ? {
          type: "suggesting",
          revision: {
            id: ids.revisionId,
            author: AUTHOR,
            date: `2026-01-01T00:00:0${second}Z`,
          },
          newIds: ids.newIds,
        }
      : { type: "editing", newIds: ids.newIds },
  }).unwrap();
  return applyDocumentOps(document, ops).unwrap().document;
};

const at = (offset: number) => ({
  story: OP_STORIES.MAIN,
  blockId: BLOCK_ID,
  offset,
});

type PastedAs = "text" | "link" | "control";

const pasted = (
  document: Document,
  offset: number,
  as: PastedAs = "text",
): Document => {
  const run: Run = { type: "run", content: [{ type: "text", text: PASTED }] };
  const contentAs: { [Kind in PastedAs]: ParagraphContent } = {
    text: run,
    link: { type: "hyperlink", anchor: "target", children: [run] },
    control: {
      type: "inlineSdt",
      properties: { sdtType: "richText", id: 90, tag: "clause" },
      content: [run],
    },
  };
  return edited(
    document,
    {
      type: "replaceFragment",
      from: at(offset),
      to: at(offset),
      paragraphs: [
        { type: "paragraph", paraId: BLOCK_ID, content: [contentAs[as]] },
      ],
      openStart: 1,
      openEnd: 1,
    },
    { tracked: true, second: 0 },
  );
};

const replaced = (
  document: Document,
  text: string,
  { by, ...how }: { by: string; tracked: boolean; second: number },
): Document => {
  const start = textIn(paragraphOf(document).content).indexOf(text);
  return edited(
    document,
    {
      type: "replaceText",
      from: at(start),
      to: at(start + text.length),
      text: by,
    },
    how,
  );
};

const rejected = (document: Document): Document => {
  const revisionIds = new Set<number>();
  const visit = (nodes: readonly InlineNode[]): void => {
    for (const node of nodes) {
      if (node.type === "insertion" || node.type === "deletion")
        revisionIds.add(node.info.id);
      visit(childNodes(node) ?? []);
    }
  };
  visit(paragraphOf(document).content);
  return applyDocumentOp(document, {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds: [...revisionIds],
    decision: REVISION_DECISIONS.REJECT,
  }).unwrap().document;
};

const pastedAs = fc.constantFrom<PastedAs[]>("text", "link", "control");
const letters = fc.shuffledSubarray([...PASTED], { minLength: PASTED.length });
const tracking = fc.array(fc.boolean(), {
  minLength: PASTED.length,
  maxLength: PASTED.length,
});
const widthOf = (document: Document): number =>
  textIn(paragraphOf(document).content).length;

describe("pasted content deleted again", () => {
  test(
    "leaves every record it cut whole, whoever deletes it and in however many pieces",
    async () => {
      await assertProperty(
        fc.property(
          pieces,
          fc.nat(),
          pastedAs,
          letters,
          tracking,
          fc.boolean(),
          (drawn, place, as, order, tracked, atOnce) => {
            const source = sourceOf(drawn);
            let document = pasted(source, place % (widthOf(source) + 1), as);
            for (const [index, letter] of (atOnce ? [PASTED] : order).entries())
              document = replaced(document, letter, {
                by: "",
                tracked: tracked.at(index) ?? false,
                second: index + 1,
              });
            expect(recordsIn(paragraphOf(document).content)).toEqual(
              recordsIn(paragraphOf(source).content),
            );
          },
        ),
        {
          id: "ops/withdrawnCuts/pasted content deleted again leaves records whole",
          numRuns: 300,
        },
      );
    },
    propertyTestTimeout(30_000),
  );

  test(
    "comes back whole from a rejection when text replaced it",
    async () => {
      await assertProperty(
        fc.property(
          pieces,
          fc.nat(),
          pastedAs,
          letters,
          fc.array(fc.constantFrom("", "t"), {
            minLength: PASTED.length,
            maxLength: PASTED.length,
          }),
          (drawn, place, as, order, texts) => {
            const source = sourceOf(drawn);
            let document = pasted(source, place % (widthOf(source) + 1), as);
            for (const [index, letter] of order.entries())
              document = replaced(document, letter, {
                by: texts.at(index) ?? "",
                tracked: true,
                second: index + 1,
              });
            expect(recordsIn(paragraphOf(rejected(document)).content)).toEqual(
              recordsIn(paragraphOf(source).content),
            );
          },
        ),
        {
          id: "ops/withdrawnCuts/pasted content replaced is rejected whole",
          numRuns: 300,
        },
      );
    },
    propertyTestTimeout(30_000),
  );

  test(
    "leaves a deletion reaching past it as the deletion without it",
    async () => {
      await assertProperty(
        fc.property(
          pieces,
          fc.nat(),
          fc.nat(2),
          fc.nat(2),
          fc.boolean(),
          (drawn, place, before, after, twice) => {
            const source = sourceOf(drawn);
            const width = widthOf(source);
            const offset = place % (width + 1);
            const from = Math.max(0, offset - before);
            const to = Math.min(width, offset + after);
            const struck = (document: Document, end: number): Document =>
              edited(
                document,
                {
                  type: "replaceText",
                  from: at(from),
                  to: at(end),
                  text: "",
                },
                { tracked: false, second: 1 },
              );
            const once = pasted(source, offset);
            const document = twice
              ? struck(
                  pasted(once, to + PASTED.length, "text"),
                  to + 2 * PASTED.length,
                )
              : struck(once, to + PASTED.length);
            expect(recordsIn(paragraphOf(document).content)).toEqual(
              recordsIn(
                paragraphOf(from === to ? source : struck(source, to)).content,
              ),
            );
          },
        ),
        {
          id: "ops/withdrawnCuts/a deletion reaching past pasted content closes its cut",
          numRuns: 300,
        },
      );
    },
    propertyTestTimeout(30_000),
  );

  test(
    "is given back exactly by undo, and a deletion that closes no cut is undone by inserting",
    async () => {
      await assertProperty(
        fc.property(
          pieces,
          fc.nat(),
          pastedAs,
          fc.nat(),
          fc.nat(),
          (drawn, place, as, start, length) => {
            const source = sourceOf(drawn);
            const width = widthOf(source);
            const offset = place % (width + 1);
            const directly = (document: Document, from: number, to: number) =>
              applyDocumentOp(document, {
                type: DOCUMENT_OP_TYPES.DELETE_RANGE,
                from: at(from),
                to: at(to),
              }).unwrap();
            const document = pasted(source, offset, as);
            const deleted = directly(document, offset, offset + PASTED.length);
            expect(
              applyDocumentOps(deleted.document, deleted.inverse).unwrap()
                .document,
            ).toEqual(document);
            const from = start % width;
            const plain = directly(
              source,
              from,
              from + 1 + (length % (width - from)),
            );
            expect(plain.inverse.map(({ type }) => type)).toEqual([
              DOCUMENT_OP_TYPES.INSERT_CONTENT,
            ]);
            expect(
              applyDocumentOps(plain.document, plain.inverse).unwrap().document,
            ).toEqual(source);
          },
        ),
        {
          id: "ops/withdrawnCuts/a deletion of pasted content is undone exactly",
          numRuns: 300,
        },
      );
    },
    propertyTestTimeout(30_000),
  );
});
