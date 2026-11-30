/**
 * Canonical session flows from rich documents: the start state is a fixture
 * grammar document (test/consumer-scenarios/support/fixture-spec.ts) with
 * fields, content controls, links, bookmarks, images, sections, moves,
 * merged and nested tables, comments and stacked revisions, not two plain
 * paragraphs, and each edit aims at any text block (cells and controls
 * included) or across blocks.
 *
 * Model-free laws after every edit: the published projection is the
 * session's document; a refused edit changes nothing; undo restores the
 * document, projection and selection exactly and redo restores the edit;
 * the session's saved package validates and reopens to the same projection.
 *
 * Opt-in while the family is new: FOLIO_FUZZ_RICH_START=1 runs it (a
 * campaign or a manual run); otherwise it is skipped.
 */

import { expect, test } from "bun:test";
import fc from "fast-check";
import type { Node as ProseNode } from "prosemirror-model";
import { EditorState, TextSelection } from "prosemirror-state";

import {
  createCanonicalSession,
  publishCanonicalProjection,
} from "../packages/core/src/canonical/canonicalSession";
import { serializeCanonicalSave } from "../packages/core/src/docx/canonicalSave";
import {
  PROSE_PARAGRAPH_SOURCE_CONTRACT_ATTR,
  PROSE_PARAGRAPH_SOURCE_TOKEN_ATTR,
  TABLE_CELL_PARAGRAPH_SOURCE_BINDING_ATTR,
} from "../packages/core/src/docx/paragraphPropertySource";
import { parseDocx } from "../packages/core/src/docx/parser";
import { toProseDoc } from "../packages/core/src/prosemirror/conversion/toProseDoc";
import { schema } from "../packages/core/src/prosemirror/schema";
import { validateDocxPackage } from "../packages/docx-core/src/validate/docx";
import { createMissingOpBurndown } from "./canonical-missing-ops";
import { renderFixtureSpec } from "./consumer-scenarios/support/fixture-render";
import { drawFixtureSpec } from "./consumer-scenarios/support/fixture-spec";
import { assertProperty, propertyTestTimeout } from "./property-testing";

const ENABLED = process.env["FOLIO_FUZZ_RICH_START"] === "1";

// Source ownership is package-specific; reopening intentionally establishes
// a new contract, inside collapsed table cells too.
const PACKAGE_SPECIFIC: ReadonlySet<string> = new Set([
  PROSE_PARAGRAPH_SOURCE_TOKEN_ATTR,
  PROSE_PARAGRAPH_SOURCE_CONTRACT_ATTR,
  TABLE_CELL_PARAGRAPH_SOURCE_BINDING_ATTR,
]);
const portableProjection = (doc: ProseNode) =>
  JSON.stringify(doc.toJSON(), (key, value) =>
    PACKAGE_SPECIFIC.has(key) ? undefined : value,
  );

const textArbitrary = fc
  .array(fc.constantFrom("a", "é", "😀", "東京", " "), {
    minLength: 1,
    maxLength: 6,
  })
  .map((characters) => characters.join(""));

const actionArbitrary = fc.record({
  kind: fc.constantFrom("replace", "delete", "cross-block", "structural-input"),
  block: fc.nat(200),
  other: fc.nat(200),
  anchor: fc.nat(100),
  head: fc.nat(100),
  text: textArbitrary,
});

/** Every text block of `doc` with the position its content starts at. */
const textBlocks = (doc: ProseNode): { node: ProseNode; start: number }[] => {
  const found: { node: ProseNode; start: number }[] = [];
  doc.descendants((node, pos) => {
    if (!node.isTextblock) return true;
    found.push({ node, start: pos + 1 });
    return false;
  });
  return found;
};

/** A position inside `block` at character gap `pick` (surrogate pairs kept whole). */
const gapIn = (
  { node, start }: { node: ProseNode; start: number },
  pick: number,
): number => {
  const gaps = [start];
  node.forEach((child, offset) => {
    if (!child.isText) {
      gaps.push(start + offset + child.nodeSize);
      return;
    }
    let cursor = start + offset;
    for (const character of child.text ?? "") {
      cursor += character.length;
      gaps.push(cursor);
    }
  });
  return gaps[pick % gaps.length] ?? start;
};

const run = ENABLED ? test : test.skip;

run(
  "canonical property flows from rich documents keep projection, exact history and saved content",
  async () => {
    const missing = createMissingOpBurndown();
    const opened = { opened: 0, refused: 0 };
    await assertProperty(
      fc.asyncProperty(
        fc.nat(2 ** 31 - 1),
        fc.array(actionArbitrary, { minLength: 1, maxLength: 16 }),
        async (fixtureSeed, actions) => {
          const { bytes } = await renderFixtureSpec(
            drawFixtureSpec(fixtureSeed),
          );
          const source = await parseDocx(bytes.slice().buffer, {
            preloadFonts: false,
            detectVariables: false,
          });
          const created = createCanonicalSession(source);
          if (created.isErr()) {
            opened.refused += 1;
            return;
          }
          opened.opened += 1;
          const session = created.value;
          let state = EditorState.create({
            schema,
            doc: session.projection.doc,
          });
          const checkProjection = () => {
            expect(state.doc.eq(session.projection.doc)).toBe(true);
            expect(
              state.doc.eq(
                toProseDoc(
                  session.document,
                  session.document.package.styles
                    ? { styles: session.document.package.styles }
                    : undefined,
                ),
              ),
            ).toBe(true);
          };
          for (const action of actions) {
            const blocks = textBlocks(state.doc);
            const block = blocks[action.block % blocks.length];
            if (block === undefined) return;
            const anchor = gapIn(block, action.anchor);
            const head =
              action.kind === "cross-block"
                ? gapIn(
                    blocks[action.other % blocks.length] ?? block,
                    action.head,
                  )
                : gapIn(block, action.head);
            const from = Math.min(anchor, head);
            const to = Math.max(anchor, head);
            state = state.apply(
              state.tr.setSelection(TextSelection.create(state.doc, from, to)),
            );
            const before = {
              document: session.document,
              projection: state.doc.toJSON(),
              selection: state.selection.toJSON(),
              version: session.version,
              undo: session.canUndo,
              redo: session.canRedo,
            };
            let text = action.text;
            if (action.kind === "structural-input") text = "\n";
            if (action.kind === "delete") text = "";
            const prepared = session.prepareReplace(state, { from, to, text });
            if (prepared.isErr()) {
              missing.record(action.kind);
              expect(session.document).toEqual(before.document);
              expect(session.version).toBe(before.version);
              expect(session.canUndo).toBe(before.undo);
              expect(session.canRedo).toBe(before.redo);
              checkProjection();
              continue;
            }
            state = publishCanonicalProjection({
              state,
              session,
              commit: prepared.value,
            }).unwrap().state;
            checkProjection();
            const after = {
              document: session.document,
              projection: state.doc.toJSON(),
              selection: state.selection.toJSON(),
            };
            state = publishCanonicalProjection({
              state,
              session,
              commit: session.prepareUndo(state).unwrap(),
            }).unwrap().state;
            checkProjection();
            expect(session.document).toEqual(before.document);
            expect(state.doc.toJSON()).toEqual(before.projection);
            expect(state.selection.toJSON()).toEqual(before.selection);
            state = publishCanonicalProjection({
              state,
              session,
              commit: session.prepareRedo(state).unwrap(),
            }).unwrap().state;
            checkProjection();
            expect(session.document).toEqual(after.document);
            expect(state.doc.toJSON()).toEqual(after.projection);
            expect(state.selection.toJSON()).toEqual(after.selection);
            // The session's own save: a direct edit across a section break
            // removes that section, which a plain full repack of the model
            // refuses by design ("use selective patching").
            const { buffer: saved } = await serializeCanonicalSave({
              snapshot: session.captureSaveSnapshot(),
            });
            expect(await validateDocxPackage(saved)).toEqual({ valid: true });
            const reopened = await parseDocx(saved, {
              preloadFonts: false,
              detectVariables: false,
            });
            const reopenedSession = createCanonicalSession(reopened).unwrap();
            expect(portableProjection(reopenedSession.projection.doc)).toEqual(
              portableProjection(state.doc),
            );
          }
        },
      ),
      {
        numRuns: 12,
        id: "canonical property flows from rich documents keep projection, exact history and saved content",
      },
    );
    console.log(
      `rich starts: ${opened.opened} opened, ${opened.refused} refused by the session`,
    );
    console.log(missing.markdown());
  },
  propertyTestTimeout(300_000),
);
