/**
 * An edit that removes all of a content control's text revises the text, not
 * the control.
 *
 * `w:sdt > w:sdtContent > w:del` deletes the control's content; accepting it
 * leaves the control standing, emptied, where a consumer shows its placeholder
 * (ECMA-376 §17.5.2, `w:placeholder`). Only a revision around the control
 * (`w:del > w:sdt`), a deletion spanning the whole control in the editor, or a
 * deleted paragraph removes it.
 */

import { describe, expect, test } from "bun:test";
import type { Node as PMNode } from "prosemirror-model";
import {
  EditorState,
  NodeSelection,
  TextSelection,
  type Transaction,
} from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  acceptAllChanges,
  rejectAllChanges,
} from "../__tests__/reference-editor/comments";
import { createSuggestionModePlugin } from "../__tests__/reference-editor/suggestionMode";
import { RELATIONSHIP_TYPES } from "../docx/relsParser";
import { createContentControlWidgetsPlugin } from "../prosemirror/plugins/contentControlWidgets";
import { schema } from "../prosemirror/schema";
import type { HeadlessReviewerSession } from "../types/canonicalCapabilities";
import { FolioDocxReviewer } from "./headless";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const XML_DECLARATION =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

const createDocx = async (bodyXml: string): Promise<ArrayBuffer> => {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `${XML_DECLARATION}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/>` +
      `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
      `</Types>`,
  );
  zip.set(
    "_rels/.rels",
    `${XML_DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.officeDocument}" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "word/document.xml",
    `${XML_DECLARATION}<w:document xmlns:w="${W}"><w:body>${bodyXml}` +
      `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`,
  );
  return zip.generate({ compression: "store" }).then((bytes) => bytes.buffer);
};

const bodyOf = async (saved: ArrayBuffer): Promise<string> => {
  const xml =
    (await (await ZipArchive.read(saved)).entry("word/document.xml")?.text()) ??
    "";
  return xml.slice(
    xml.indexOf("<w:body>") + "<w:body>".length,
    xml.indexOf("<w:sectPr>"),
  );
};

const CONTROL_PROPERTIES =
  '<w:sdtPr><w:alias w:val="Name"/><w:id w:val="7"/>' +
  '<w:placeholder><w:docPart w:val="DefaultPlaceholder"/></w:placeholder></w:sdtPr>';

const FIXTURES = [
  {
    kind: "inline",
    find: "John",
    bodyXml:
      '<w:p><w:r><w:t xml:space="preserve">Name: </w:t></w:r>' +
      `<w:sdt>${CONTROL_PROPERTIES}<w:sdtContent><w:r><w:t>John</w:t></w:r></w:sdtContent></w:sdt>` +
      '<w:r><w:t xml:space="preserve"> pays.</w:t></w:r></w:p>',
    acceptedText: "Name:  pays.",
  },
  {
    kind: "block",
    find: "Clause text",
    bodyXml:
      "<w:p><w:r><w:t>Before.</w:t></w:r></w:p>" +
      `<w:sdt>${CONTROL_PROPERTIES}<w:sdtContent>` +
      "<w:p><w:r><w:t>Clause text</w:t></w:r></w:p></w:sdtContent></w:sdt>" +
      "<w:p><w:r><w:t>After.</w:t></w:r></w:p>",
    acceptedText: "",
  },
] as const;

const MODES = ["tracked-changes", "suggested"] as const;

type DeleteControlTextOptions = {
  fixture: (typeof FIXTURES)[number];
  mode: (typeof MODES)[number] | "direct";
  session: HeadlessReviewerSession;
};

const deleteControlText = async ({
  fixture,
  mode,
  session,
}: DeleteControlTextOptions) => {
  const source = await createDocx(fixture.bodyXml);
  const original = await bodyOf(
    await (await FolioDocxReviewer.fromBuffer(source, { session })).toBuffer(),
  );
  const reviewer = await FolioDocxReviewer.fromBuffer(source, { session });
  const blockWithControl = reviewer
    .snapshot()
    .blocks.find((candidate) => candidate.text.includes(fixture.find));
  if (!blockWithControl) {
    throw new Error("expected the control's block");
  }
  const result = reviewer.applyOperations(
    [
      {
        id: "empty",
        type: "replaceInBlock",
        blockId: blockWithControl.id,
        find: fixture.find,
        replace: "",
      },
    ],
    { undefinedReferences: "refuse", mode },
  );
  expect(result.skipped).toEqual([]);
  return { reviewer, original, blockId: blockWithControl.id };
};

const controlCount = (xml: string): number =>
  (xml.match(/<w:sdt>/gu) ?? []).length;

test.each(["canonical"] as const)(
  "tracked text replacement starting inside an inline control keeps it (%s)",
  async (session) => {
    const source = await createDocx(
      `<w:p><w:sdt>${CONTROL_PROPERTIES}<w:sdtContent><w:r><w:t xml:space="preserve">Seller </w:t></w:r></w:sdtContent></w:sdt>` +
        '<w:hyperlink w:anchor="target"><w:r><w:t xml:space="preserve">Seller </w:t></w:r></w:hyperlink></w:p>',
    );
    const reviewer = await FolioDocxReviewer.fromBuffer(source, { session });
    const block = reviewer.snapshot().blocks.at(0);
    if (block === undefined) throw new Error("Expected the control paragraph");
    const result = reviewer.applyOperations(
      [
        {
          id: "replace",
          type: "replaceInBlock",
          blockId: block.id,
          find: "Seller S",
          replace: "XS",
        },
      ],
      {
        mode: "tracked-changes",
        wordDiff: { granularity: "word" },
        undefinedReferences: "refuse",
      },
    );
    expect(result.skipped).toEqual([]);
    const reopened = await FolioDocxReviewer.fromBuffer(
      await reviewer.toBuffer(),
      { session },
    );
    expect(reopened.acceptAll().resolved).toBeGreaterThan(0);
    expect(reopened.getChanges()).toEqual([]);
    expect(reopened.snapshot().blocks.at(0)?.text).toBe("XSeller ");
    expect(controlCount(await bodyOf(await reopened.toBuffer()))).toBe(1);
  },
);

describe.each([
  "canonical",
] as const satisfies readonly HeadlessReviewerSession[])(
  "deleting all of a content control's text (%s)",
  (session) => {
    for (const fixture of FIXTURES) {
      test(`a direct text deletion leaves the ${fixture.kind} control, emptied`, async () => {
        const { reviewer } = await deleteControlText({
          fixture,
          mode: "direct",
          session,
        });
        const saved = await bodyOf(await reviewer.toBuffer());
        expect(controlCount(saved)).toBe(1);
        expect(saved).toContain('<w:docPart w:val="DefaultPlaceholder"/>');
        expect(saved).not.toContain(fixture.find);
      });

      for (const mode of MODES) {
        test(`accepting leaves the ${fixture.kind} control, emptied (${mode})`, async () => {
          const { reviewer, blockId } = await deleteControlText({
            fixture: fixture,
            mode: mode,
            session,
          });
          if (mode === "suggested")
            expect(reviewer.acceptSuggestion("empty")).toBe(true);
          reviewer.acceptAll();
          const accepted = await bodyOf(await reviewer.toBuffer());
          expect(controlCount(accepted)).toBe(1);
          expect(accepted).toContain('<w:alias w:val="Name"/>');
          expect(accepted).toContain('<w:docPart w:val="DefaultPlaceholder"/>');
          expect(accepted).not.toContain(fixture.find);
          expect(
            reviewer.snapshot().blocks.find((block) => block.id === blockId)
              ?.text,
          ).toBe(fixture.acceptedText);
        });

        test(`rejecting restores the ${fixture.kind} control (${mode})`, async () => {
          const { reviewer, original } = await deleteControlText({
            fixture: fixture,
            mode: mode,
            session,
          });
          reviewer.rejectAll();
          expect(await bodyOf(await reviewer.toBuffer())).toBe(original);
        });
      }

      test(`the saved redline keeps the ${fixture.kind} deletion inside the control`, async () => {
        const { reviewer } = await deleteControlText({
          fixture: fixture,
          mode: "tracked-changes",
          session,
        });
        const saved = await reviewer.toBuffer();
        expect(await bodyOf(saved)).toMatch(
          /<w:sdtContent>(?:<w:p\b[^>]*>)?<w:del /u,
        );
        const reopened = await FolioDocxReviewer.fromBuffer(saved, { session });
        reopened.acceptAll();
        expect(controlCount(await bodyOf(await reopened.toBuffer()))).toBe(1);
      });
    }

    test("accepting one change by its id leaves the control too", async () => {
      const { reviewer } = await deleteControlText({
        fixture: FIXTURES[0],
        mode: "tracked-changes",
        session,
      });
      for (const change of reviewer.getChanges()) {
        reviewer.acceptChange(change);
      }
      const accepted = await bodyOf(await reviewer.toBuffer());
      expect(controlCount(accepted)).toBe(1);
      expect(accepted).not.toContain("John");
    });

    test("a deleted paragraph takes its controls with it", async () => {
      const reviewer = await FolioDocxReviewer.fromBuffer(
        await createDocx(
          FIXTURES[0].bodyXml + "<w:p><w:r><w:t>Next.</w:t></w:r></w:p>",
        ),
        { session },
      );
      const block = reviewer.snapshot().blocks.at(0);
      if (!block) {
        throw new Error("expected a block");
      }
      reviewer.applyOperations(
        [{ id: "drop", type: "deleteBlock", blockId: block.id }],
        {
          snapshot: reviewer.snapshot(),
          undefinedReferences: "refuse",
          mode: "tracked-changes",
        },
      );
      const saved = await reviewer.toBuffer();
      // The paragraph's deletion is written around the control, not inside it.
      expect(await bodyOf(saved)).toContain(
        "<w:sdtContent><w:r><w:delText>John</w:delText>",
      );
      for (const accepting of [
        reviewer,
        await FolioDocxReviewer.fromBuffer(saved, { session }),
      ]) {
        accepting.acceptAll();
        const accepted = await bodyOf(await accepting.toBuffer());
        expect(controlCount(accepted)).toBe(0);
        expect(
          accepting.snapshot().blocks.map((candidate) => candidate.text),
        ).toEqual(["Next."]);
      }
    });
  },
);

describe("a tracked deletion typed in the editor", () => {
  const CONTROL_TEXT = "John";

  /** `Name: [John] pays.` with suggestion mode on; returns the control's position. */
  const editorState = (lock?: "contentLocked") => {
    const control = schema.node(
      "sdt",
      { sdtType: "richText", tag: "bound", ...(lock ? { lock } : {}) },
      [schema.text(CONTROL_TEXT)],
    );
    const paragraph = schema.node("paragraph", null, [
      schema.text("Name: "),
      control,
      schema.text(" pays."),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [paragraph]),
      plugins: [
        createSuggestionModePlugin(true, "Reviewer"),
        createContentControlWidgetsPlugin(),
      ],
    });
    const controlPos = 1 + "Name: ".length;
    return { state, controlPos, controlEnd: controlPos + control.nodeSize };
  };

  const pressKey = (state: EditorState, key: "Backspace" | "Delete") => {
    let next = state;
    const view = {
      get state() {
        return next;
      },
      dispatch(transaction: Transaction) {
        next = next.apply(transaction);
      },
    };
    // SAFETY: the suggestion-mode key handler reads only the view's `state`
    // and `dispatch`, and only the event's `key`.
    const editorView = view as unknown as EditorView;
    const event = { key } as KeyboardEvent;
    let handled = false;
    for (const plugin of next.plugins) {
      if (plugin.props.handleKeyDown?.call(plugin, editorView, event)) {
        handled = true;
        break;
      }
    }
    return { handled, state: next };
  };

  const backspaceOver = (
    state: EditorState,
    from: number,
    to: number,
  ): EditorState => {
    const selected = state.apply(
      state.tr.setSelection(TextSelection.create(state.doc, from, to)),
    );
    const result = pressKey(selected, "Backspace");
    expect(result.handled).toBe(true);
    return result.state;
  };

  const resolve = (
    state: EditorState,
    command: typeof acceptAllChanges,
  ): PMNode => {
    let next = state;
    command()(state, (transaction) => {
      next = state.apply(transaction);
    });
    return next.doc;
  };

  const controlsIn = (doc: PMNode): string[] => {
    const controls: string[] = [];
    doc.descendants((node) => {
      if (node.type.name === "sdt") {
        controls.push(node.textContent);
      }
      return true;
    });
    return controls;
  };

  test("over the control's text only, accepting leaves the control, emptied", () => {
    const { state, controlPos } = editorState();
    const deleted = backspaceOver(
      state,
      controlPos + 1,
      controlPos + 1 + CONTROL_TEXT.length,
    );
    expect(controlsIn(resolve(deleted, acceptAllChanges))).toEqual([""]);
    expect(resolve(deleted, rejectAllChanges).eq(state.doc)).toBe(true);
  });

  test("across the whole control, accepting removes it as deleting it directly would", () => {
    const { state, controlPos, controlEnd } = editorState();
    const deleted = backspaceOver(state, controlPos - 1, controlEnd + 1);
    const accepted = resolve(deleted, acceptAllChanges);
    expect(controlsIn(accepted)).toEqual([]);
    expect(accepted.textContent).toBe("Name:pays.");
    expect(controlsIn(resolve(deleted, rejectAllChanges))).toEqual([
      CONTROL_TEXT,
    ]);
  });

  test.each(["Backspace", "Delete"] as const)(
    "%s selects a content-locked control before a tracked whole-control deletion",
    (key) => {
      const { state, controlPos, controlEnd } = editorState("contentLocked");
      const caret = key === "Backspace" ? controlEnd : controlPos;
      const atEdge = state.apply(
        state.tr.setSelection(TextSelection.create(state.doc, caret)),
      );

      const selected = pressKey(atEdge, key);
      expect(selected.handled).toBe(true);
      expect(selected.state.selection).toBeInstanceOf(NodeSelection);
      expect(selected.state.doc.eq(state.doc)).toBe(true);

      const deleted = pressKey(selected.state, key);
      expect(deleted.handled).toBe(true);
      expect(controlsIn(resolve(deleted.state, acceptAllChanges))).toEqual([]);
      expect(controlsIn(resolve(deleted.state, rejectAllChanges))).toEqual([
        CONTROL_TEXT,
      ]);
    },
  );
});
