import { describe, expect, test } from "bun:test";
import { EditorState, Selection, TextSelection } from "prosemirror-state";

import { formatParaId, normalizeForOps, OP_STORIES } from "@stll/docx-core/ops";

import { assertExactModel } from "../../../../test/exactModel";
import { createCanonicalSession } from "../canonical/canonicalSession";
import type { Document, Paragraph } from "../types/document";
import { prepareCanonicalCommands } from "./canonicalStructure";

const makeDoc = (count: number): Document => {
  const content: Paragraph[] = Array.from({ length: count }, (_, i) => ({
    type: "paragraph",
    paraId: formatParaId(i + 1),
    content: [
      { type: "run", content: [{ type: "text", text: `Para ${i + 1}` }] },
    ],
  }));
  return normalizeForOps({
    package: {
      document: {
        content,
        sections: [{ content: [...content], properties: {} }],
      },
    },
  });
};

describe("CanonicalSession.prepareIntents coalescing", () => {
  test("bulk formatParagraph stays ONE undo step in editing and suggesting modes", () => {
    for (const mode of ["editing", "suggesting"] as const) {
      const doc = makeDoc(25);
      const session = createCanonicalSession(doc).unwrap();
      if (mode === "suggesting") {
        session.setMode({ type: "suggesting", author: "Tester" });
      }
      const proj = session.projectStory(OP_STORIES.MAIN).unwrap();
      let state = EditorState.create({ doc: proj.doc });
      state = state.apply(
        state.tr.setSelection(
          TextSelection.create(
            state.doc,
            Selection.atStart(state.doc).from,
            Selection.atEnd(state.doc).to,
          ),
        ),
      );
      const positions: number[] = [];
      state.doc.descendants((node, pos) => {
        if (node.type.name === "paragraph") positions.push(pos + 1);
      });
      const commit = prepareCanonicalCommands(
        session,
        state,
        positions.map((at) => ({
          type: "formatParagraph" as const,
          at,
          patch: { alignment: "center" as const },
        })),
      ).unwrap();
      state = state.apply(commit.transaction);
      commit.publish().unwrap();

      // Single undo restores the exact original document
      const undo = session.prepareUndo(state).unwrap();
      state = state.apply(undo.transaction);
      undo.publish().unwrap();
      assertExactModel(session.document, doc);
      // No second undo step should exist
      expect(session.prepareUndo(state).isErr()).toBe(true);
    }
  });

  test("dependent intents targeting the same paragraph see the earlier intent's document", () => {
    const doc = makeDoc(5);
    const session = createCanonicalSession(doc).unwrap();
    const proj = session.projectStory(OP_STORIES.MAIN).unwrap();
    let state = EditorState.create({ doc: proj.doc });
    const at = { story: OP_STORIES.MAIN, blockId: formatParaId(1), offset: 0 };

    const commit = session
      .prepareIntents(state, {
        intents: [
          { type: "formatParagraph", at, patch: { alignment: "center" } },
          { type: "formatParagraph", at, patch: { alignment: "right" } },
        ],
      })
      .unwrap();
    state = state.apply(commit.transaction);
    commit.publish().unwrap();

    const first = session.document.package.document.content[0];
    expect(first?.type === "paragraph" && first.formatting?.alignment).toBe(
      "right",
    );
  });
});
