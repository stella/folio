/**
 * The hyperlink popup's Edit and Remove change the link under the caret in an
 * editor whose edits go through its canonical session, editing or suggesting.
 * Where the session cannot take the edit, they report so and leave the
 * selection where it was.
 */
import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import { TextSelection } from "prosemirror-state";
import { EditorView } from "prosemirror-view";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { buildRawPackage, SECTION } from "../__tests__/documentShapes";
import { parseDocx } from "../docx/parser";
import {
  editHyperlinkAtCursor,
  linkTextAtCursor,
  removeHyperlinkAtCursor,
} from "../prosemirror/commands/hyperlink";
import {
  decideDocumentEdit,
  type DocumentEditOutcome,
} from "../prosemirror/documentEdit";
import { singletonManager } from "../prosemirror/schema";
import {
  CANONICAL_CONDITION,
  type CanonicalCondition,
} from "../types/canonicalCapabilities";
import type { Document } from "../types/document";
import { DOCUMENT_EDIT_KIND } from "../types/documentEditKind";
import {
  createHiddenEditorManager,
  type HiddenEditorManagerDeps,
} from "./hiddenEditorManager";

const R_NS =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const HREF = "https://example.test/";
const OTHER_HREF = "https://example.test/other";
const NEW_HREF = "https://example.test/new";

const relationship = (id: string, target: string) =>
  `<Relationship Id="${id}" Type="${R_NS}/hyperlink" Target="${target}" TargetMode="External"/>`;
const text = (value: string) =>
  `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const link = (id: string, runs: string) =>
  `<w:hyperlink r:id="${id}">${runs}</w:hyperlink>`;

const LINKED = {
  relationships: [relationship("rIdLink", HREF)],
  body:
    text("See ") +
    link("rIdLink", "<w:r><w:rPr><w:b/></w:rPr><w:t>the site</w:t></w:r>") +
    text(" now"),
};
/** Two links side by side, which the caret at their seam touches both of. */
const SEAM = {
  relationships: [
    relationship("rIdLink", HREF),
    relationship("rIdOther", OTHER_HREF),
  ],
  body: link("rIdLink", text("first")) + link("rIdOther", text("second")),
};
/** One link whose runs differ in formatting, which a click lands on one of. */
const SPLIT = {
  relationships: [relationship("rIdLink", HREF)],
  body:
    text("See ") +
    link(
      "rIdLink",
      '<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">the </w:t></w:r>' +
        "<w:r><w:rPr><w:i/></w:rPr><w:t>site</w:t></w:r>",
    ) +
    text(" now"),
};
/** A link whose run holds a tab between its words. */
const TABBED = {
  relationships: [relationship("rIdLink", HREF)],
  body:
    text("See ") +
    link("rIdLink", "<w:r><w:t>the</w:t><w:tab/><w:t>site</w:t></w:r>") +
    text(" now"),
};

type Mode = "editing" | "suggesting";
type Fixture = typeof LINKED;

/** Text runs the document holds, with their link and other marks, in order. */
const linkedRuns = (view: EditorView) => {
  const runs: { text: string; href: string | null; marks: string[] }[] = [];
  view.state.doc.descendants((node) => {
    if (!node.isText) return true;
    const linkMark = node.marks.find(({ type }) => type.name === "hyperlink");
    runs.push({
      text: node.text ?? "",
      href: linkMark === undefined ? null : String(linkMark.attrs["href"]),
      marks: node.marks
        .map(({ type }) => type.name)
        .filter((name) => name !== "hyperlink"),
    });
    return false;
  });
  return runs;
};

type PopupEditorOptions = {
  mode: Mode;
  fixture: Fixture;
  /** The caret goes this far into the first text run holding `needle`. */
  caret: { needle: string; offset: number };
  readOnly?: boolean;
};

const openPopupEditor = async ({
  mode,
  fixture,
  caret,
  readOnly = false,
}: PopupEditorOptions) => {
  const releaseDom = acquireHarnessDom();
  const host = document.createElement("div");
  document.body.append(host);
  const source: Document = await parseDocx(
    await buildRawPackage({
      styles: null,
      relationships: fixture.relationships,
      body: `<w:p>${fixture.body}</w:p>${SECTION()}`,
    }),
    { preloadFonts: false, detectVariables: false },
  );
  const refused: string[] = [];
  const deps = {
    getHost: () => host,
    getDocument: () => source,
    getStyles: () => source.package.styles ?? null,
    getEmbeddedFontFamilyMap: () => undefined,
    getExtensionManager: () => undefined,
    getExternalPlugins: () => [],
    getReadOnly: () => readOnly,
    getDocumentIdentity: () => "hyperlink-popup",
    getDocumentContext: () => source,
    getEditingMode: () => mode,
    getSuggestionAuthor: () => "Editor",
    onTransaction: () => undefined,
    onCanonicalCompositionLayout: () => undefined,
    onSelectionChange: () => undefined,
    onKeyDown: () => false,
    onReadOnlyEditAttempt: () => undefined,
    onEditorViewReady: () => undefined,
    onEditorViewDestroy: () => undefined,
    onRemoteSelectionsChange: () => undefined,
    onSessionRefusal: (message: string) => refused.push(message),
    onCanonicalPasteWarnings: () => undefined,
  } satisfies HiddenEditorManagerDeps;
  const manager = createHiddenEditorManager(deps);
  manager.ensureView();
  const view = manager.getView() ?? panic("The body editor did not mount.");
  let at: number | undefined;
  view.state.doc.descendants((node, position) => {
    if (at === undefined && node.isText && node.text?.includes(caret.needle))
      at = position + (node.text?.indexOf(caret.needle) ?? 0) + caret.offset;
    return at === undefined;
  });
  view.dispatch(
    view.state.tr.setSelection(
      TextSelection.create(
        view.state.doc,
        at ?? panic(`No run holds "${caret.needle}".`),
      ),
    ),
  );
  const opened = view.state;
  return {
    view,
    refused,
    changed: () => !view.state.doc.eq(opened.doc),
    selectionKept: () => view.state.selection.eq(opened.selection),
    release: () => {
      manager.destroyView();
      host.remove();
      releaseDom();
    },
  };
};

/**
 * The bold "the site" run after its link changes: rewritten in place when
 * editing; when suggesting, the linked run kept as a deletion beside the
 * relinked one as an insertion.
 */
const linkChange = (
  mode: Mode,
  { from, to }: { from: string; to: string | null },
) => {
  switch (mode) {
    case "editing":
      return [{ text: "the site", href: to, marks: ["bold"] }];
    case "suggesting":
      return [
        { text: "the site", href: from, marks: ["bold", "deletion"] },
        { text: "the site", href: to, marks: ["bold", "insertion"] },
      ];
    default:
      mode satisfies never;
      return panic(`Unknown mode ${String(mode)}.`);
  }
};

const commands = singletonManager.getCommands();
const IN_LINK = { needle: "the site", offset: 2 };
const APPLIED = { type: "applied" } as const satisfies DocumentEditOutcome;
const refusedFor = (condition: CanonicalCondition): DocumentEditOutcome => ({
  type: "refused",
  edit: DOCUMENT_EDIT_KIND.hyperlink,
  reason: { condition },
});

describe.each<Mode>(["editing", "suggesting"])("the popup, %s", (mode) => {
  test("Remove takes the link off the run under the caret", async () => {
    const editor = await openPopupEditor({
      mode,
      fixture: LINKED,
      caret: IN_LINK,
    });
    try {
      expect(
        removeHyperlinkAtCursor(editor.view, { popupHref: HREF, commands }),
      ).toEqual(APPLIED);
      expect(editor.refused).toEqual([]);
      expect(editor.changed()).toBe(true);
      expect(linkedRuns(editor.view)).toEqual([
        { text: "See ", href: null, marks: [] },
        ...linkChange(mode, { from: HREF, to: null }),
        { text: " now", href: null, marks: [] },
      ]);
    } finally {
      editor.release();
    }
  });

  test("Edit with the text kept changes only the href", async () => {
    const editor = await openPopupEditor({
      mode,
      fixture: LINKED,
      caret: IN_LINK,
    });
    try {
      expect(
        editHyperlinkAtCursor(editor.view, {
          displayText: "the site",
          href: NEW_HREF,
          popupHref: HREF,
          commands,
        }),
      ).toEqual(APPLIED);
      expect(editor.refused).toEqual([]);
      expect(editor.changed()).toBe(true);
      expect(linkedRuns(editor.view)).toEqual([
        { text: "See ", href: null, marks: [] },
        ...linkChange(mode, { from: HREF, to: NEW_HREF }),
        { text: " now", href: null, marks: [] },
      ]);
    } finally {
      editor.release();
    }
  });

  test("Edit with new text replaces the link's text and href", async () => {
    const editor = await openPopupEditor({
      mode,
      fixture: LINKED,
      caret: IN_LINK,
    });
    try {
      expect(
        editHyperlinkAtCursor(editor.view, {
          displayText: "our page",
          href: NEW_HREF,
          popupHref: HREF,
          commands,
        }),
      ).toEqual(APPLIED);
      expect(editor.refused).toEqual([]);
      expect(editor.changed()).toBe(true);
      const runs = linkedRuns(editor.view);
      if (mode === "editing") {
        expect(editor.view.state.doc.textContent).toBe("See our page now");
        expect(runs.filter(({ href }) => href !== null)).toMatchObject([
          { text: "our page", href: NEW_HREF },
        ]);
      } else {
        expect(runs).toContainEqual(
          expect.objectContaining({
            text: "our page",
            href: NEW_HREF,
            marks: expect.arrayContaining(["insertion"]),
          }),
        );
        expect(runs).toContainEqual(
          expect.objectContaining({
            text: "the site",
            marks: expect.arrayContaining(["deletion"]),
          }),
        );
      }
    } finally {
      editor.release();
    }
  });
});

describe("the popup picks the link it names", () => {
  test.each([
    { popupHref: HREF, kept: OTHER_HREF, gone: "first" },
    { popupHref: OTHER_HREF, kept: HREF, gone: "second" },
  ])(
    "at the seam of two links, Remove takes the one at $popupHref",
    async ({ popupHref, kept, gone }) => {
      const editor = await openPopupEditor({
        mode: "editing",
        fixture: SEAM,
        caret: { needle: "first", offset: 5 },
      });
      try {
        expect(
          removeHyperlinkAtCursor(editor.view, { popupHref, commands }),
        ).toEqual(APPLIED);
        const runs = linkedRuns(editor.view);
        expect(runs.find(({ text: value }) => value === gone)?.href).toBe(null);
        expect(runs.filter(({ href }) => href !== null)).toMatchObject([
          { href: kept },
        ]);
      } finally {
        editor.release();
      }
    },
  );

  test("Remove takes a link off both sides of a tab it holds", async () => {
    const editor = await openPopupEditor({
      mode: "editing",
      fixture: TABBED,
      caret: { needle: "the", offset: 1 },
    });
    try {
      expect(
        removeHyperlinkAtCursor(editor.view, { popupHref: HREF, commands }),
      ).toEqual(APPLIED);
      expect(
        linkedRuns(editor.view).filter(({ href }) => href !== null),
      ).toEqual([]);
    } finally {
      editor.release();
    }
  });

  test("the popup reads the whole link, so an address edit from a fragment keeps every run", async () => {
    const editor = await openPopupEditor({
      mode: "editing",
      fixture: SPLIT,
      caret: { needle: "site", offset: 2 },
    });
    try {
      const displayText = linkTextAtCursor(editor.view.state, HREF);
      expect(displayText).toBe("the site");
      expect(
        editHyperlinkAtCursor(editor.view, {
          displayText: displayText ?? "",
          href: NEW_HREF,
          popupHref: HREF,
          commands,
        }),
      ).toEqual(APPLIED);
      expect(linkedRuns(editor.view)).toEqual([
        { text: "See ", href: null, marks: [] },
        { text: "the ", href: NEW_HREF, marks: ["bold"] },
        { text: "site", href: NEW_HREF, marks: ["italic"] },
        { text: " now", href: null, marks: [] },
      ]);
    } finally {
      editor.release();
    }
  });

  test("Edit that changes nothing reports the link unchanged", async () => {
    const editor = await openPopupEditor({
      mode: "editing",
      fixture: LINKED,
      caret: IN_LINK,
    });
    try {
      expect(
        editHyperlinkAtCursor(editor.view, {
          displayText: "the site",
          href: HREF,
          popupHref: HREF,
          commands,
        }),
      ).toEqual({ type: "unchanged" });
      expect(editor.changed()).toBe(false);
      expect(editor.selectionKept()).toBe(true);
    } finally {
      editor.release();
    }
  });
});

describe("where the edit cannot be made", () => {
  test("a read-only editor reports Remove refused and keeps the selection", async () => {
    const editor = await openPopupEditor({
      mode: "editing",
      fixture: LINKED,
      caret: IN_LINK,
      readOnly: true,
    });
    try {
      expect(
        removeHyperlinkAtCursor(editor.view, { popupHref: HREF, commands }),
      ).toEqual(refusedFor(CANONICAL_CONDITION.notEditable));
      expect(editor.changed()).toBe(false);
      expect(editor.selectionKept()).toBe(true);
    } finally {
      editor.release();
    }
  });

  test("a view with no command owner hands the edit to its gate, whose refusal stands", async () => {
    const editor = await openPopupEditor({
      mode: "editing",
      fixture: LINKED,
      caret: IN_LINK,
    });
    const gated: EditorView = new EditorView(document.createElement("div"), {
      state: editor.view.state,
      dispatchTransaction: (transaction) => {
        if (transaction.docChanged) {
          decideDocumentEdit(transaction, {
            type: "refused",
            reason: { condition: CANONICAL_CONDITION.notEditable },
          });
          return;
        }
        gated.updateState(gated.state.apply(transaction));
      },
    });
    try {
      const opened = gated.state;
      expect(
        removeHyperlinkAtCursor(gated, { popupHref: HREF, commands }),
      ).toEqual(refusedFor(CANONICAL_CONDITION.notEditable));
      expect(gated.state.doc).toBe(opened.doc);
      expect(gated.state.selection.eq(opened.selection)).toBe(true);
    } finally {
      gated.destroy();
      editor.release();
    }
  });

  test("a caret no longer in a link refuses the edit as stale", async () => {
    const editor = await openPopupEditor({
      mode: "editing",
      fixture: LINKED,
      caret: { needle: "See", offset: 1 },
    });
    try {
      expect(
        editHyperlinkAtCursor(editor.view, {
          displayText: "the site",
          href: NEW_HREF,
          popupHref: HREF,
          commands,
        }),
      ).toEqual(refusedFor(CANONICAL_CONDITION.stale));
      expect(editor.changed()).toBe(false);
    } finally {
      editor.release();
    }
  });
});

/** Where each piece of text links to, with all the link's address is made of. */
const addresses = (view: EditorView) => {
  const found: Record<string, unknown>[] = [];
  view.state.doc.descendants((node) => {
    const linkMark = node.marks.find(({ type }) => type.name === "hyperlink");
    if (!node.isText || linkMark === undefined) return true;
    if (node.marks.some(({ type }) => type.name === "deletion")) return false;
    const { href, anchor, rId, tooltip } = linkMark.attrs;
    found.push({ href, anchor: anchor ?? null, rId, tooltip: tooltip ?? null });
    return false;
  });
  return found;
};

describe.each<Mode>(["editing", "suggesting"])(
  "an address left as it is, %s",
  (mode) => {
    test.each([
      { target: HREF, anchor: "" },
      { target: "HTTPS://Example.TEST", anchor: "" },
      { target: "https://example.test/a b", anchor: "" },
      { target: "https://example.test/", anchor: "part" },
      { target: "ftp://example.test/file", anchor: "" },
      { target: "ftp://example.test/file", anchor: "part" },
      { target: "../terms.docx", anchor: "" },
    ])(
      "stays through a new tip and a new text: $target $anchor",
      async ({ target, anchor }) => {
        const attribute = anchor === "" ? "" : ` w:anchor="${anchor}"`;
        for (const change of [
          { displayText: "the site", tooltip: "New tip" },
          { displayText: "our page", tooltip: undefined },
        ]) {
          const editor = await openPopupEditor({
            mode,
            fixture: {
              relationships: [relationship("rIdLink", target)],
              body: `${text("See ")}<w:hyperlink r:id="rIdLink"${attribute}>${text("the site")}</w:hyperlink>${text(" now")}`,
            },
            caret: IN_LINK,
          });
          try {
            const [before] = addresses(editor.view);
            const href = String(before?.["href"]);
            expect(
              editHyperlinkAtCursor(editor.view, {
                displayText: change.displayText,
                href,
                popupHref: href,
                tooltip: change.tooltip,
                commands,
              }),
            ).toEqual(APPLIED);
            expect(addresses(editor.view)).toEqual([
              { ...before, tooltip: change.tooltip ?? null },
            ]);
          } finally {
            editor.release();
          }
        }
      },
    );
  },
);

test("an address the document cannot take leaves the link as it was", async () => {
  const editor = await openPopupEditor({
    mode: "editing",
    fixture: LINKED,
    caret: IN_LINK,
  });
  try {
    expect(
      editHyperlinkAtCursor(editor.view, {
        displayText: "the site",
        href: "ftp://example.test/new",
        popupHref: HREF,
        commands,
      }),
    ).toEqual(refusedFor(CANONICAL_CONDITION.invalidRequest));
    expect(editor.changed()).toBe(false);
  } finally {
    editor.release();
  }
});

test("a host that answers the selection with another one stops the edit", async () => {
  const editor = await openPopupEditor({
    mode: "editing",
    fixture: LINKED,
    caret: IN_LINK,
  });
  const view: EditorView = new EditorView(document.createElement("div"), {
    state: editor.view.state,
    dispatchTransaction: (transaction) => {
      view.updateState(view.state.apply(transaction));
      if (transaction.selectionSet && view.state.selection.from !== 1)
        view.dispatch(
          view.state.tr.setSelection(
            TextSelection.create(view.state.doc, 1, 4),
          ),
        );
    },
  });
  try {
    const { doc } = view.state;
    expect(
      editHyperlinkAtCursor(view, {
        displayText: "the site",
        href: NEW_HREF,
        popupHref: HREF,
        commands,
      }),
    ).toEqual(refusedFor(CANONICAL_CONDITION.stale));
    expect(view.state.doc).toBe(doc);
  } finally {
    view.destroy();
    editor.release();
  }
});
