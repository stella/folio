import { expect, test } from "bun:test";
import * as fc from "fast-check";
import { type Node as PMNode, Schema } from "prosemirror-model";
import { EditorState, TextSelection } from "prosemirror-state";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { CANONICAL_PROJECTION_META } from "./canonicalProjectionMeta";
import { committedPositions } from "./committedPositions";

const schema = new Schema({
  nodes: {
    doc: { content: "block+" },
    box: { content: "block+", group: "block" },
    paragraph: {
      content: "text*",
      group: "block",
      attrs: { version: { default: 0 } },
    },
    text: {},
  },
  marks: { bold: {} },
});

const paragraph = (text: string, version = 0) =>
  schema.node("paragraph", { version }, text === "" ? [] : [schema.text(text)]);

/** Put `after` in place of `before` as a commit does: every block anew. */
const commit = (before: PMNode, after: PMNode, head?: number) => {
  const { tr } = EditorState.create({ doc: before });
  tr.replaceWith(0, before.content.size, after.content);
  if (head !== undefined) tr.setSelection(TextSelection.create(tr.doc, head));
  return committedPositions(tr.setMeta(CANONICAL_PROJECTION_META, {}));
};

const characters = (doc: PMNode) => {
  const found = new Map<string, number>();
  doc.descendants((node, position) => {
    if (node.isText)
      for (const [index, character] of [...(node.text ?? "")].entries())
        found.set(character, position + index);
  });
  return found;
};

const editArb = fc.record({
  length: fc.integer({ min: 0, max: 6 }),
  type: fc.constantFrom("none", "insert", "delete", "replace", "restyle"),
  at: fc.nat(6),
  size: fc.integer({ min: 1, max: 3 }),
});

test(
  "a character that a commit leaves in place keeps the range that stands on it",
  async () => {
    await assertProperty(
      fc.property(
        fc.array(editArb, { minLength: 1, maxLength: 5 }),
        fc.boolean(),
        fc.boolean(),
        (edits, isNested, isSplit) => {
          // Every character is its own, so the reading says where each went.
          let code = 0x4e_00;
          const own = (length: number) =>
            String.fromCodePoint(...Array.from({ length }, () => (code += 1)));
          const before: PMNode[] = [];
          const after: PMNode[] = [];
          for (const [index, { length, type, at, size }] of edits.entries()) {
            const text = own(length);
            before.push(paragraph(text));
            // A split and other edits together leave no single reading.
            if (isSplit) {
              if (index > 0) after.push(paragraph(text));
              else
                after.push(
                  paragraph(text.slice(0, at), 1),
                  paragraph(text.slice(at), 2),
                );
              continue;
            }
            const start = Math.min(at, length);
            const isRemoving = type === "delete" || type === "replace";
            const isWriting = type === "insert" || type === "replace";
            after.push(
              paragraph(
                text.slice(0, start) +
                  (isWriting ? own(size) : "") +
                  text.slice(isRemoving ? start + size : start),
                type === "none" ? 0 : 1,
              ),
            );
          }
          const wrap = (blocks: PMNode[]) =>
            schema.node(
              "doc",
              null,
              isNested ? [schema.node("box", null, blocks)] : blocks,
            );
          const old = wrap(before);
          const next = wrap(after);
          const positions = commit(old, next);
          const places = characters(next);
          for (const [character, from] of characters(old)) {
            const place = places.get(character);
            if (place === undefined) continue;
            expect([
              positions.map(from, 1),
              positions.map(from + 1, -1),
            ]).toEqual([place, place + 1]);
          }
        },
      ),
      { id: "positions-through-a-commit", numRuns: 300 },
    );
  },
  propertyTestTimeout(20_000),
);

test("a letter typed beside the same letter goes in at the caret", () => {
  const before = schema.node("doc", null, [paragraph("aab")]);
  const after = schema.node("doc", null, [paragraph("aaab", 1)]);
  for (const typedAt of [1, 2, 3]) {
    const positions = commit(before, after, typedAt + 1);
    expect(positions.map(typedAt, -1)).toBe(typedAt);
    expect(positions.map(typedAt, 1)).toBe(typedAt + 1);
  }
});
