/**
 * Typing, Enter, a paste, a table and a picture at a field that opens in one
 * paragraph and reaches its result in a later one: each goes before the field
 * where its paragraph shows a place there, and is refused inside its code.
 */
import { describe, expect, test } from "bun:test";
import { EditorState, TextSelection } from "prosemirror-state";

import type { Paragraph, Table } from "@stll/docx-core/model";
import {
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type EditorIntent,
  OP_STORIES,
  type TextPosition,
} from "@stll/docx-core/ops";

import {
  AFTER,
  CODE_ONLY,
  FIRST,
  LAST,
  packageOf,
  SPANNING,
} from "../ai-edits/__fixtures__/spanningField";
import { FolioDocxReviewer } from "../ai-edits/headless";
import {
  type CanonicalCommit,
  createCanonicalSession,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import { parseDocx } from "../docx/parser";
import { repackDocx } from "../docx/rezip";
import { schema } from "../prosemirror/schema";
import { CANONICAL_RULE } from "../types/canonicalCapabilities";
import { readModel } from "../types/documentModel";

const MODES = ["editing", "suggesting"] as const;
type Mode = (typeof MODES)[number];

const openEditor = async (mode: Mode) => {
  const document = await parseDocx(await packageOf(SPANNING), {
    preloadFonts: false,
    detectVariables: false,
  });
  const session = createCanonicalSession(
    document,
    document.package.styles,
  ).unwrap();
  if (mode === "suggesting")
    session.setMode({ type: "suggesting", author: "Test" });
  let state = EditorState.create({ schema, doc: session.projection.doc });
  return {
    session,
    state: () => state,
    publish: (commit: CanonicalCommit) => {
      state = publishCanonicalProjection({ state, commit, session }).unwrap()
        .state;
    },
    caretAt: (id: string, side: "start" | "end") => {
      let at: number | undefined;
      state.doc.descendants((node, position) => {
        if (node.attrs["paraId"] === id)
          at = position + 1 + (side === "end" ? node.content.size : 0);
      });
      if (at === undefined) throw new Error(`No paragraph ${id}`);
      state = state.apply(
        state.tr.setSelection(TextSelection.create(state.doc, at)),
      );
    },
    type: (text: string) =>
      session.prepareReplace(state, {
        from: state.selection.from,
        to: state.selection.to,
        text,
        semantic: "typing",
      }),
    add: (make: (at: TextPosition) => EditorIntent) =>
      session.prepareIntent(
        state,
        make(session.projection.inputAddressAt(state.selection.from).unwrap()),
      ),
    /** The texts a reader sees once the document is saved and its changes accepted. */
    saved: async () => {
      const reviewer = await FolioDocxReviewer.fromBuffer(
        await repackDocx(readModel(session.document)),
      );
      reviewer.acceptAll();
      const reopened = await FolioDocxReviewer.fromBuffer(
        await reviewer.toBuffer(),
      );
      return reopened.getContent().map(({ text }) => text);
    },
  };
};

const words = (text: string): Paragraph => ({
  type: "paragraph",
  content: [{ type: "run", content: [{ type: "text", text }] }],
});
const TABLE: Table = {
  type: "table",
  rows: [
    {
      type: "tableRow",
      cells: [{ type: "tableCell", content: [words("Cell")] }],
    },
  ],
};
const PICTURE: Paragraph = {
  type: "paragraph",
  content: [
    {
      type: "run",
      content: [
        {
          type: "drawing",
          image: {
            type: "image",
            src: "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
            size: { width: 9525, height: 9525 },
            wrap: { type: "inline" },
          },
        },
      ],
    },
  ],
};

const paste =
  (paragraphs: readonly Paragraph[]) =>
  (at: TextPosition): EditorIntent => ({
    type: "replaceFragment",
    from: at,
    to: at,
    paragraphs,
    openStart: 1,
    openEnd: 1,
  });
const pasteTable = (at: TextPosition): EditorIntent => ({
  type: "pasteBlocks",
  from: at,
  to: at,
  blocks: [TABLE],
  openStart: 0,
  openEnd: 0,
});

const ORIGINAL = ["Before", "", "yes after", "Last"];

describe.each(MODES)("a field over several paragraphs, %s", (mode) => {
  test("typing at the visible end of its first paragraph stays visible", async () => {
    const editor = await openEditor(mode);
    editor.caretAt(FIRST, "end");
    for (const letter of " it") editor.publish(editor.type(letter).unwrap());
    expect(await editor.saved()).toEqual(["Before it", ...ORIGINAL.slice(1)]);
  });

  test("Enter at that end leaves the field with the new paragraph, and typing goes on before it", async () => {
    const editor = await openEditor(mode);
    editor.caretAt(FIRST, "end");
    editor.publish(editor.session.prepareSplit(editor.state()).unwrap());
    editor.publish(editor.type("New").unwrap());
    expect(await editor.saved()).toEqual([
      "Before",
      "New",
      ...ORIGINAL.slice(1),
    ]);
  });

  test.each([
    { name: "a paste", make: paste([words(" pasted")]), shows: "pasted" },
    {
      name: "a paste of two paragraphs",
      make: paste([words(" one"), words("two")]),
      shows: "two",
    },
    { name: "a table", make: pasteTable, shows: "Cell" },
  ])("$name at that end stays visible", async ({ make, shows }) => {
    const editor = await openEditor(mode);
    editor.caretAt(FIRST, "end");
    editor.publish(editor.add(make).unwrap());
    const saved = await editor.saved();
    expect(saved.join("\n")).toContain(shows);
    expect(saved.join("\n")).toContain("Before");
    expect(saved.slice(-3)).toEqual(ORIGINAL.slice(-3));
  });

  test("a picture at that end goes before the field", async () => {
    const editor = await openEditor(mode);
    editor.caretAt(FIRST, "end");
    editor.publish(editor.add(paste([PICTURE])).unwrap());
    const xml = JSON.stringify(
      editor.session.document.package.document.content,
    );
    expect(xml.indexOf('"drawing"')).toBeGreaterThan(-1);
    expect(xml.indexOf('"drawing"')).toBeLessThan(xml.indexOf("fldCharType"));
  });

  test("inside its code every one of them is refused and changes nothing", async () => {
    const editor = await openEditor(mode);
    editor.caretAt(CODE_ONLY, "start");
    const attempts = [
      editor.type("x"),
      editor.session.prepareSplit(editor.state()),
      editor.add(paste([words("pasted")])),
      editor.add(pasteTable),
      editor.add(paste([PICTURE])),
    ];
    for (const attempt of attempts) {
      if (attempt.isOk()) throw new Error("An edit inside the code was taken");
      expect(attempt.error).toMatchObject({
        reason: "refused",
        ground: { rule: CANONICAL_RULE.fieldInstruction },
      });
      expect(attempt.error.message).toContain(FIRST);
      expect(attempt.error.message).toContain(LAST);
    }
    expect(await editor.saved()).toEqual(ORIGINAL);
  });

  test("its result and the text after it take typing", async () => {
    const editor = await openEditor(mode);
    editor.caretAt(LAST, "end");
    editor.publish(editor.type("!").unwrap());
    editor.caretAt(AFTER, "end");
    editor.publish(editor.type("!").unwrap());
    expect(await editor.saved()).toEqual(["Before", "", "yes after!", "Last!"]);
  });
});

test("undo takes back what was typed before the field", async () => {
  const editor = await openEditor("editing");
  editor.caretAt(FIRST, "end");
  editor.publish(editor.type("x").unwrap());
  editor.publish(editor.session.prepareUndo(editor.state()).unwrap());
  expect(await editor.saved()).toEqual(ORIGINAL);
});

test("an edit another author already made there is taken as it is", async () => {
  const editor = await openEditor("editing");
  const commit = editor.session.prepareRemote(editor.state(), {
    type: "rebased",
    batches: [
      {
        schema: DOCUMENT_OP_SCHEMA_VERSION,
        opId: "theirs",
        actor: "another",
        baseRev: 0,
        revision: 1,
        kind: "edit",
        ops: [
          {
            type: DOCUMENT_OP_TYPES.INSERT_TEXT,
            at: { story: OP_STORIES.MAIN, blockId: CODE_ONLY, offset: 0 },
            text: "theirs",
            runProps: {},
          },
        ],
      },
    ],
  });
  editor.publish(commit.unwrap());
  expect(JSON.stringify(editor.session.document)).toContain("theirs");
});
