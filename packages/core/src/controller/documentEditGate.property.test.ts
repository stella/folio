import { panic } from "better-result";
import { expect, test } from "bun:test";
import * as fc from "fast-check";
import { type Node as ProseMirrorNode, Slice } from "prosemirror-model";
import { Plugin, TextSelection } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

import { DOCUMENT_OP_TYPES } from "@stll/docx-core/ops";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { INTENDED_EDIT_REFUSALS } from "../__tests__/intendedEditRefusals";
import type { ViewStatePlugin } from "../internal/viewStatePlugins";
import {
  removeContentControlEdit,
  setContentControlContentEdit,
  setContentControlValueEdit,
} from "../prosemirror/commands/contentControlEdits";
import {
  editHyperlinkAtCursor,
  removeHyperlinkAtCursor,
} from "../prosemirror/commands/hyperlink";
import {
  applyImageTransform,
  insertPicture,
  replaceImageFromFile,
} from "../prosemirror/commands/image";
import { replaceSelectionWithSymbol } from "../prosemirror/commands/insertSymbol";
import {
  buildPlainTextSlice,
  pastePlainTextSlice,
} from "../prosemirror/commands/pastePlainText";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import {
  dispatchDocumentEdit,
  type DocumentEditOutcome,
  sessionRefusalGround,
} from "../prosemirror/documentEdit";
import { executeEditorCommand } from "../prosemirror/executeEditorCommand";
import {
  redoCommand,
  undoCommand,
} from "../prosemirror/extensions/core/historyCommands";
import {
  commitImageAttrs,
  commitImageInlineMove,
} from "../prosemirror/imageCommit";
import { insertTableOfContentsInView } from "../prosemirror/insertOperations";
import { templateDirectivesKey } from "../prosemirror/plugins/templateDirectives";
import { singletonManager } from "../prosemirror/schema";
import { CANONICAL_CONDITION } from "../types/canonicalCapabilities";
import type { CanonicalRefusalGround } from "../types/canonicalCapabilities";
import { CANONICAL_CAPABILITIES } from "../types/canonicalCapabilityRegistry";
import type { Document } from "../types/document";
import {
  DOCUMENT_EDIT_KIND,
  type DocumentEditKind,
} from "../types/documentEditKind";
import { createEmptyDocument } from "../utils/createDocument";
import { CanonicalSessionRefusalError } from "./canonicalSessionRefusalError";
import { createHeaderFooterEditorManager } from "./headerFooterEditorManager";
import {
  createHiddenEditorManager,
  type HiddenEditorManagerDeps,
} from "./hiddenEditorManager";
import { createNoteEditorManager } from "./noteEditorManager";

/** A transaction labelled with an edit kind, dispatched outside the session's operations. */
type ListedEdit = {
  edit: DocumentEditKind;
  run: (view: EditorView) => DocumentEditOutcome;
};

const rawEdit = (edit: DocumentEditKind): ListedEdit => ({
  edit,
  run: (view) =>
    dispatchDocumentEdit(view, view.state.tr.insertText("value"), edit),
});

/**
 * Every kind as a raw transaction: a gate refuses each under its kind's
 * ground. What each owner's own edit does is the owned edits' test.
 */
const LISTED_EDITS = {
  insertSymbol: rawEdit(DOCUMENT_EDIT_KIND.insertSymbol),
  insertPicture: rawEdit(DOCUMENT_EDIT_KIND.insertPicture),
  replacePicture: rawEdit(DOCUMENT_EDIT_KIND.replacePicture),
  pictureLayout: rawEdit(DOCUMENT_EDIT_KIND.pictureLayout),
  pictureProperties: rawEdit(DOCUMENT_EDIT_KIND.pictureProperties),
  contentControlValue: rawEdit(DOCUMENT_EDIT_KIND.contentControlValue),
  contentControlContent: rawEdit(DOCUMENT_EDIT_KIND.contentControlContent),
  contentControlRemoval: rawEdit(DOCUMENT_EDIT_KIND.contentControlRemoval),
  tableOfContents: rawEdit(DOCUMENT_EDIT_KIND.tableOfContents),
  plainTextPaste: rawEdit(DOCUMENT_EDIT_KIND.plainTextPaste),
  hyperlink: rawEdit(DOCUMENT_EDIT_KIND.hyperlink),
} as const satisfies Record<DocumentEditKind, ListedEdit>;

/** The listed edits a header editor's gate refuses as made outside its operations. */
const minimalDeps = (
  host: HTMLElement,
  overrides: Partial<HiddenEditorManagerDeps>,
): HiddenEditorManagerDeps => {
  const source = createEmptyDocument({ initialText: "Before the edits" });
  return {
    getHost: () => host,
    getDocument: () => source,
    getStyles: () => null,
    getExtensionManager: () => singletonManager,
    getExternalPlugins: () => [],
    getReadOnly: () => false,
    getDocumentIdentity: () => "0",
    getDocumentContext: () => source,
    onTransaction: () => {},
    onCanonicalCompositionLayout: () => {},
    getEmbeddedFontFamilyMap: () => undefined,
    onSelectionChange: () => {},
    onKeyDown: () => false,
    onCopy: () => {},
    onCut: () => {},
    onPaste: () => {},
    onReadOnlyEditAttempt: () => {},
    onEditorViewReady: () => {},
    onEditorViewDestroy: () => {},
    onRemoteSelectionsChange: () => {},
    ...overrides,
  };
};

test(
  "every listed edit is refused under its kind's ground, the page holds the document, and each refusal is reported once",
  async () => {
    const releaseDom = acquireHarnessDom();
    try {
      await assertProperty(
        fc.property(
          fc.array(fc.constantFrom(...Object.values(LISTED_EDITS)), {
            minLength: 1,
            maxLength: 12,
          }),
          (edits) => {
            const host = document.createElement("div");
            document.body.append(host);
            const reports: CanonicalSessionRefusalError[] = [];
            const manager = createHiddenEditorManager(
              minimalDeps(host, {
                onSessionRefusal: (message, ground, error) =>
                  reports.push(
                    error instanceof CanonicalSessionRefusalError
                      ? error
                      : new CanonicalSessionRefusalError({ ground, message }),
                  ),
              }),
            );
            try {
              manager.ensureView();
              const view = manager.getView() ?? panic("No editor view");
              // All in one gesture: nothing between the edits starts another.
              for (const listed of edits) {
                const before = view.state.doc;
                const reported = reports.length;
                const outcome = listed.run(view);
                expect(outcome).toEqual({
                  type: "refused",
                  edit: listed.edit,
                  reason: sessionRefusalGround(listed.edit),
                });
                expect(view.state.doc).toBe(before);
                expect(reports.length).toBe(reported + 1);
                expect(reports.at(-1)?.edit).toBe(listed.edit);
                expect(reports.at(-1)?.ground).toEqual(
                  sessionRefusalGround(listed.edit),
                );
                const canonical =
                  manager.api.getCanonicalDocument() ??
                  panic("No canonical document");
                expect(view.state.doc.textContent).toBe(
                  toProseDoc(canonical).textContent,
                );
              }
            } finally {
              manager.destroyView();
              host.remove();
            }
          },
        ),
        {
          id: "every listed edit is refused under its kind's ground, the page holds the document, and each refusal is reported once",
          numRuns: 15,
        },
      );
    } finally {
      releaseDom();
    }
  },
  propertyTestTimeout(20_000),
);

test("the listed edits cover every edit kind", () => {
  expect(new Set(Object.values(LISTED_EDITS).map(({ edit }) => edit))).toEqual(
    new Set(Object.values(DOCUMENT_EDIT_KIND)),
  );
});

test("an edit whose own steps change nothing owns the change a plugin appends to it", () => {
  const releaseDom = acquireHarnessDom();
  try {
    const host = document.createElement("div");
    document.body.append(host);
    // A view-state plugin is the kind a body editor lets append transactions.
    const appending = new Plugin({
      key: templateDirectivesKey.createKey(),
      viewState: {
        key: templateDirectivesKey.key,
      } satisfies ViewStatePlugin,
      appendTransaction: (transactions, _old, state) =>
        transactions.some((transaction) => transaction.getMeta("append"))
          ? state.tr.insertText("appended", 1)
          : null,
    });
    const reports: (Error | undefined)[] = [];
    const manager = createHiddenEditorManager(
      minimalDeps(host, {
        getExternalPlugins: () => [appending],
        onSessionRefusal: (_message, _ground, error) => reports.push(error),
      }),
    );
    try {
      manager.ensureView();
      const view = manager.getView() ?? panic("No editor view");
      const before = view.state.doc;
      expect(
        dispatchDocumentEdit(
          view,
          view.state.tr.setMeta("append", true),
          DOCUMENT_EDIT_KIND.insertSymbol,
        ),
      ).toEqual({
        type: "refused",
        edit: DOCUMENT_EDIT_KIND.insertSymbol,
        reason: { condition: CANONICAL_CONDITION.hostTransaction },
      });
      expect(view.state.doc).toBe(before);
      expect(reports).toHaveLength(1);
      const [report] = reports;
      expect(
        report instanceof CanonicalSessionRefusalError ? report.edit : null,
      ).toBe(DOCUMENT_EDIT_KIND.insertSymbol);
    } finally {
      manager.destroyView();
      host.remove();
    }
  } finally {
    releaseDom();
  }
});

test("a refusal names the edit and the gate's reason", () => {
  const releaseDom = acquireHarnessDom();
  try {
    const host = document.createElement("div");
    document.body.append(host);
    const manager = createHiddenEditorManager(
      minimalDeps(host, { onSessionRefusal: () => {} }),
    );
    try {
      manager.ensureView();
      const view = manager.getView() ?? panic("No editor view");
      expect(LISTED_EDITS.insertSymbol.run(view)).toEqual({
        type: "refused",
        edit: DOCUMENT_EDIT_KIND.insertSymbol,
        reason: { condition: CANONICAL_CONDITION.hostTransaction },
      });
    } finally {
      manager.destroyView();
      host.remove();
    }
  } finally {
    releaseDom();
  }
});

test(
  "a header editor refuses every listed edit, read-only or not, and reports each once",
  async () => {
    const releaseDom = acquireHarnessDom();
    try {
      await assertProperty(
        fc.property(
          fc.array(
            fc.tuple(
              fc.boolean(),
              fc.constantFrom(...Object.values(LISTED_EDITS)),
            ),
            {
              minLength: 1,
              maxLength: 8,
            },
          ),
          (steps) => {
            const bodyHost = document.createElement("div");
            const storyHost = document.createElement("div");
            document.body.append(bodyHost, storyHost);
            let readOnly = false;
            const reports: CanonicalSessionRefusalError[] = [];
            const report = (
              message: string,
              ground: CanonicalRefusalGround,
              error?: Error,
            ) =>
              reports.push(
                error instanceof CanonicalSessionRefusalError
                  ? error
                  : new CanonicalSessionRefusalError({ ground, message }),
              );
            const manager = createHiddenEditorManager(
              minimalDeps(bodyHost, {
                onTransaction: () => parts.sync(),
                onSessionRefusal: report,
              }),
            );
            const parts = createHeaderFooterEditorManager({
              getHost: () => storyHost,
              getCanonicalApi: () => manager.api,
              readCanonicalDocument: () => manager.readCanonicalDocument(),
              getStyles: () => null,
              getReadOnly: () => readOnly,
              onSessionRefusal: report,
            });
            try {
              manager.ensureView();
              expect(
                manager.api.applyCanonicalOperations([
                  {
                    type: DOCUMENT_OP_TYPES.CREATE_HEADER_FOOTER,
                    sectionIndex: 0,
                    story: { kind: "header", rId: "rIdHeader" },
                    referenceType: "default",
                    content: [
                      {
                        type: "paragraph",
                        paraId: "23456781",
                        content: [
                          {
                            type: "run",
                            content: [{ type: "text", text: "Header" }],
                          },
                        ],
                      },
                    ],
                  },
                ]),
              ).toBe(true);
              const header =
                parts.getView("rIdHeader") ?? panic("No header editor");
              for (const [stepReadOnly, listed] of steps) {
                readOnly = stepReadOnly;
                const before = header.state.doc;
                const reported = reports.length;
                const outcome = listed.run(header);
                expect(outcome).toEqual({
                  type: "refused",
                  edit: listed.edit,
                  reason: readOnly
                    ? { condition: CANONICAL_CONDITION.notEditable }
                    : sessionRefusalGround(listed.edit),
                });
                expect(header.state.doc).toBe(before);
                expect(reports.length).toBe(reported + 1);
                expect(reports.at(-1)?.edit).toBe(listed.edit);
              }
            } finally {
              parts.destroy();
              manager.destroyView();
              bodyHost.remove();
              storyHost.remove();
            }
          },
        ),
        {
          id: "a header editor refuses every listed edit, read-only or not, and reports each once",
          numRuns: 10,
        },
      );
    } finally {
      releaseDom();
    }
  },
  propertyTestTimeout(20_000),
);

test(
  "a note editor refuses every listed edit, read-only or not, and reports each once",
  async () => {
    const releaseDom = acquireHarnessDom();
    try {
      await assertProperty(
        fc.property(
          fc.array(
            fc.tuple(
              fc.boolean(),
              fc.constantFrom(...Object.values(LISTED_EDITS)),
            ),
            {
              minLength: 1,
              maxLength: 8,
            },
          ),
          (steps) => {
            const bodyHost = document.createElement("div");
            const storyHost = document.createElement("div");
            document.body.append(bodyHost, storyHost);
            const source = createEmptyDocument({ initialText: "Body" });
            source.package.footnotes = [
              {
                type: "footnote",
                id: 1,
                content: [
                  {
                    type: "paragraph",
                    paraId: "34567812",
                    content: [
                      {
                        type: "run",
                        content: [{ type: "text", text: "Note" }],
                      },
                    ],
                  },
                ],
              },
            ];
            let readOnly = false;
            const reports: CanonicalSessionRefusalError[] = [];
            const report = (
              message: string,
              ground: CanonicalRefusalGround,
              error?: Error,
            ) =>
              reports.push(
                error instanceof CanonicalSessionRefusalError
                  ? error
                  : new CanonicalSessionRefusalError({ ground, message }),
              );
            const manager = createHiddenEditorManager(
              minimalDeps(bodyHost, {
                getDocument: () => source,
                getDocumentContext: () => source,
                onSessionRefusal: report,
              }),
            );
            const notes = createNoteEditorManager({
              getHost: () => storyHost,
              getCanonicalApi: () => manager.api,
              readCanonicalDocument: () => manager.readCanonicalDocument(),
              getStyles: () => null,
              getReadOnly: () => readOnly,
              onSessionRefusal: report,
            });
            try {
              manager.ensureView();
              const note =
                notes.activate({ kind: "footnote", noteId: 1 }) ??
                panic("No note editor");
              for (const [stepReadOnly, listed] of steps) {
                readOnly = stepReadOnly;
                const before = note.state.doc;
                const reported = reports.length;
                const outcome = listed.run(note);
                expect(outcome).toEqual({
                  type: "refused",
                  edit: listed.edit,
                  reason: readOnly
                    ? { condition: CANONICAL_CONDITION.notEditable }
                    : sessionRefusalGround(listed.edit),
                });
                expect(note.state.doc).toBe(before);
                expect(reports.length).toBe(reported + 1);
                expect(reports.at(-1)?.edit).toBe(listed.edit);
              }
            } finally {
              notes.destroy();
              manager.destroyView();
              bodyHost.remove();
              storyHost.remove();
            }
          },
        ),
        {
          id: "a note editor refuses every listed edit, read-only or not, and reports each once",
          numRuns: 10,
        },
      );
    } finally {
      releaseDom();
    }
  },
  propertyTestTimeout(20_000),
);

/** A heading, a checkbox control and a paragraph holding a link, for the owned edits. */
const controlBlocks = (): Document["package"]["document"]["content"] => [
  {
    type: "paragraph",
    paraId: "10000000",
    formatting: { outlineLevel: { kind: "heading", level: 0 } },
    content: [{ type: "run", content: [{ type: "text", text: "Before" }] }],
  },
  {
    type: "blockSdt",
    properties: { sdtType: "checkbox", checked: false, id: 7, tag: "box" },
    content: [
      {
        type: "paragraph",
        paraId: "20000000",
        content: [{ type: "run", content: [{ type: "text", text: "☐" }] }],
      },
    ],
  },
  {
    type: "paragraph",
    paraId: "30000000",
    content: [
      { type: "run", content: [{ type: "text", text: "After " }] },
      {
        type: "hyperlink",
        href: "https://link.example/",
        children: [{ type: "run", content: [{ type: "text", text: "link" }] }],
      },
    ],
  },
];

const PIXEL =
  "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=";

/** Insert a picture through the session and return where it sits. */
const placePicture = (view: EditorView): number => {
  expect(insertPicture(view, { src: PIXEL, width: 1, height: 1 })).toEqual({
    type: "applied",
  });
  let found = -1;
  view.state.doc.descendants((node, pos) => {
    if (found < 0 && node.type.name === "image") found = pos;
    return found < 0;
  });
  return found < 0 ? panic("No picture placed") : found;
};

/** Put the caret inside the link's text and return where it sits. */
const caretInLink = (view: EditorView): number => {
  let at = -1;
  view.state.doc.descendants((node, pos) => {
    if (at < 0 && node.isText && node.text === "link") at = pos + 2;
    return at < 0;
  });
  if (at < 0) panic("No link text");
  view.dispatch(
    view.state.tr.setSelection(TextSelection.create(view.state.doc, at)),
  );
  return at;
};

/**
 * An edit as its owner makes it. What a session makes of it is not written
 * here: it is applied, unless the edit is one of the intended refusals.
 */
type OwnedEdit = {
  edit: DocumentEditKind;
  /** Puts the edit's target in place through the session; returns its position. */
  prepare?: (view: EditorView) => number;
  run: (
    view: EditorView,
    target: number,
  ) => DocumentEditOutcome | Promise<DocumentEditOutcome>;
};

const OWNED_EDITS = {
  symbol: {
    edit: DOCUMENT_EDIT_KIND.insertSymbol,
    run: (view) => replaceSelectionWithSymbol(view, "§"),
  },
  picture: {
    edit: DOCUMENT_EDIT_KIND.insertPicture,
    run: (view) => insertPicture(view, { src: PIXEL, width: 1, height: 1 }),
  },
  tableOfContents: {
    edit: DOCUMENT_EDIT_KIND.tableOfContents,
    run: (view) => insertTableOfContentsInView(view, { title: "Contents" }),
  },
  plainTextPaste: {
    edit: DOCUMENT_EDIT_KIND.plainTextPaste,
    run: (view) =>
      pastePlainTextSlice(
        view,
        buildPlainTextSlice("pasted", view.state.schema),
      ),
  },
  contentControlValue: {
    edit: DOCUMENT_EDIT_KIND.contentControlValue,
    run: (view) =>
      setContentControlValueEdit(
        view,
        { tag: "box" },
        { kind: "checkbox", checked: true },
      ),
  },
  contentControlContent: {
    edit: DOCUMENT_EDIT_KIND.contentControlContent,
    run: (view) => setContentControlContentEdit(view, { tag: "box" }, "Filled"),
  },
  contentControlRemoval: {
    edit: DOCUMENT_EDIT_KIND.contentControlRemoval,
    run: (view) => removeContentControlEdit(view, { tag: "box" }),
  },
  replacePicture: {
    edit: DOCUMENT_EDIT_KIND.replacePicture,
    prepare: placePicture,
    run: async (view, at) => {
      const bytes = Uint8Array.from(
        atob(PIXEL.slice(PIXEL.indexOf(",") + 1)),
        (character) => character.charCodeAt(0),
      );
      const result = await replaceImageFromFile(
        view,
        at,
        new File([bytes], "pixel.png", { type: "image/png" }),
      );
      return result.isOk() ? result.value : panic(result.error.message);
    },
  },
  hyperlinkEdit: {
    edit: DOCUMENT_EDIT_KIND.hyperlink,
    prepare: caretInLink,
    run: (view) =>
      editHyperlinkAtCursor(view, {
        displayText: "linked",
        href: "https://other.example/",
        popupHref: undefined,
        commands: singletonManager.getCommands(),
      }),
  },
  hyperlinkRemoval: {
    edit: DOCUMENT_EDIT_KIND.hyperlink,
    prepare: caretInLink,
    run: (view) =>
      removeHyperlinkAtCursor(view, {
        popupHref: undefined,
        commands: singletonManager.getCommands(),
      }),
  },
} as const satisfies Record<string, OwnedEdit>;

// Owner commands that reach the gate as raw transactions.
const UNROUTED_OWNED_EDITS = {
  pictureLayout: {
    edit: DOCUMENT_EDIT_KIND.pictureLayout,
    prepare: placePicture,
    run: (view, at) => applyImageTransform(view, at, "rotateCW"),
  },
  pictureMove: {
    edit: DOCUMENT_EDIT_KIND.pictureLayout,
    prepare: placePicture,
    run: (view, at) => {
      const outcome = commitImageInlineMove(view, at, 1);
      return outcome.type === "applied" ? { type: "applied" } : outcome;
    },
  },
  pictureProperties: {
    edit: DOCUMENT_EDIT_KIND.pictureProperties,
    prepare: placePicture,
    run: (view, at) => {
      const outcome = commitImageAttrs(
        view,
        at,
        { alt: "A picture" },
        DOCUMENT_EDIT_KIND.pictureProperties,
      );
      return outcome.type === "applied" ? { type: "applied" } : outcome;
    },
  },
} as const satisfies Record<string, OwnedEdit>;

test("every intended refusal has its documented reason and an owned edit", () => {
  for (const { edit, gap, reason } of INTENDED_EDIT_REFUSALS) {
    expect(CANONICAL_CAPABILITIES[gap].kind).toBe("refusal");
    expect(reason.length).toBeGreaterThan(0);
    expect(
      Object.values(OWNED_EDITS).some((owned) => owned.edit === edit),
    ).toBe(true);
  }
});

test("the owned edits cover every edit kind", () => {
  const owned = [
    ...Object.values(OWNED_EDITS),
    ...Object.values(UNROUTED_OWNED_EDITS),
  ];
  expect(new Set(owned.map(({ edit }) => edit))).toEqual(
    new Set(Object.values(DOCUMENT_EDIT_KIND)),
  );
});

/** A view the owned edits run in, with what its session reports and holds. */
type EditSession = {
  view: EditorView;
  reports: CanonicalRefusalGround[];
  /** The session's document for the view's story, as the view shows it. */
  held: () => ProseMirrorNode;
  /** The session's main story, as the body view shows it. */
  body: () => ProseMirrorNode;
  /** Brings the view in line with the editor, as a host's render does. */
  sync: () => void;
  /** How often the editor was told of an edit attempted while read-only. */
  readOnlyAttempts: () => number;
  close: () => void;
};

type OpenSession = (isReadOnly?: () => boolean) => EditSession;

const HEADER_STORY = { kind: "header", rId: "rIdHeader" } as const;
const NOTE_STORY = { kind: "footnote", id: 1 } as const;

const openBodySession: OpenSession = (isReadOnly = () => false) => {
  const host = document.createElement("div");
  document.body.append(host);
  const source = createEmptyDocument();
  source.package.document.content = controlBlocks();
  const reports: CanonicalRefusalGround[] = [];
  let readOnlyAttempts = 0;
  const manager = createHiddenEditorManager(
    minimalDeps(host, {
      getDocument: () => source,
      getDocumentContext: () => source,
      getReadOnly: isReadOnly,
      onReadOnlyEditAttempt: () => {
        readOnlyAttempts += 1;
      },
      onSessionRefusal: (_message, ground) => reports.push(ground),
    }),
  );
  manager.ensureView();
  return {
    view: manager.getView() ?? panic("No editor view"),
    reports,
    held: () =>
      toProseDoc(
        manager.api.getCanonicalDocument() ?? panic("No canonical document"),
      ),
    body: () => manager.getView()?.state.doc ?? panic("No editor view"),
    sync: () => manager.syncEditable(),
    readOnlyAttempts: () => readOnlyAttempts,
    close: () => {
      manager.destroyView();
      host.remove();
    },
  };
};

const openHeaderSession: OpenSession = (isReadOnly = () => false) => {
  const bodyHost = document.createElement("div");
  const storyHost = document.createElement("div");
  document.body.append(bodyHost, storyHost);
  const reports: CanonicalRefusalGround[] = [];
  let readOnlyAttempts = 0;
  // One read-only state for the body and the story, as a host has.
  const manager = createHiddenEditorManager(
    minimalDeps(bodyHost, {
      getReadOnly: isReadOnly,
      onReadOnlyEditAttempt: () => {
        readOnlyAttempts += 1;
      },
      onTransaction: () => parts.sync(),
      onSessionRefusal: (_message, ground) => reports.push(ground),
    }),
  );
  const parts = createHeaderFooterEditorManager({
    getHost: () => storyHost,
    getCanonicalApi: () => manager.api,
    readCanonicalDocument: () => manager.readCanonicalDocument(),
    getStyles: () => null,
    getReadOnly: isReadOnly,
    onSessionRefusal: (_message, ground) => reports.push(ground),
  });
  manager.ensureView();
  expect(
    manager.api.applyCanonicalOperations([
      {
        type: DOCUMENT_OP_TYPES.CREATE_HEADER_FOOTER,
        sectionIndex: 0,
        story: HEADER_STORY,
        referenceType: "default",
        content: controlBlocks(),
      },
    ]),
  ).toBe(true);
  return {
    view: parts.getView(HEADER_STORY.rId) ?? panic("No header editor"),
    reports,
    held: () =>
      manager.api.getCanonicalStoryProjection(HEADER_STORY) ??
      panic("No header story"),
    body: () => manager.getView()?.state.doc ?? panic("No editor view"),
    sync: () => parts.sync(),
    readOnlyAttempts: () => readOnlyAttempts,
    close: () => {
      parts.destroy();
      manager.destroyView();
      bodyHost.remove();
      storyHost.remove();
    },
  };
};

const openNoteSession: OpenSession = (isReadOnly = () => false) => {
  const bodyHost = document.createElement("div");
  const storyHost = document.createElement("div");
  document.body.append(bodyHost, storyHost);
  const source = createEmptyDocument({ initialText: "Body" });
  source.package.footnotes = [
    { type: "footnote", id: NOTE_STORY.id, content: controlBlocks() },
  ];
  const reports: CanonicalRefusalGround[] = [];
  let readOnlyAttempts = 0;
  const manager = createHiddenEditorManager(
    minimalDeps(bodyHost, {
      getDocument: () => source,
      getDocumentContext: () => source,
      getReadOnly: isReadOnly,
      onReadOnlyEditAttempt: () => {
        readOnlyAttempts += 1;
      },
      onSessionRefusal: (_message, ground) => reports.push(ground),
    }),
  );
  const notes = createNoteEditorManager({
    getHost: () => storyHost,
    getCanonicalApi: () => manager.api,
    readCanonicalDocument: () => manager.readCanonicalDocument(),
    getStyles: () => null,
    getReadOnly: isReadOnly,
    onSessionRefusal: (_message, ground) => reports.push(ground),
  });
  manager.ensureView();
  return {
    view:
      notes.activate({ kind: NOTE_STORY.kind, noteId: NOTE_STORY.id }) ??
      panic("No note editor"),
    reports,
    held: () =>
      manager.api.getCanonicalStoryProjection(NOTE_STORY) ??
      panic("No note story"),
    body: () => manager.getView()?.state.doc ?? panic("No editor view"),
    sync: () => notes.sync(),
    readOnlyAttempts: () => readOnlyAttempts,
    close: () => {
      notes.destroy();
      manager.destroyView();
      bodyHost.remove();
      storyHost.remove();
    },
  };
};

const STORY_SESSIONS = {
  header: openHeaderSession,
  note: openNoteSession,
} as const satisfies Record<string, OpenSession>;

/** Run an owned edit in a session: applied, unless it is an intended refusal. */
const VIEW_PLACE = { body: "body", story: "story" } as const;
type ViewPlace = (typeof VIEW_PLACE)[keyof typeof VIEW_PLACE];

/**
 * Edits only the body view makes: a table of contents lists the body's
 * headings, so a story's session refuses one as an invalid request.
 */
const BODY_ONLY_EDITS: ReadonlySet<DocumentEditKind> = new Set([
  DOCUMENT_EDIT_KIND.tableOfContents,
]);

/** Why a session refuses an owned edit made in `place`, or nothing when it applies. */
const ownedEditRefusal = (
  owned: OwnedEdit,
  place: ViewPlace,
): CanonicalRefusalGround | undefined => {
  if (place === VIEW_PLACE.story && BODY_ONLY_EDITS.has(owned.edit))
    return { condition: CANONICAL_CONDITION.invalidRequest };
  const intended = INTENDED_EDIT_REFUSALS.find(
    ({ edit }) => edit === owned.edit,
  );
  return intended === undefined ? undefined : { gap: intended.gap };
};

const expectOwnedEditIn =
  (open: OpenSession, place: ViewPlace) =>
  async (_name: string, owned: OwnedEdit): Promise<void> => {
    const releaseDom = acquireHarnessDom();
    const session = open();
    try {
      const { view, reports } = session;
      expect(reports).toEqual([]);
      const reason = ownedEditRefusal(owned, place);
      const target = owned.prepare?.(view) ?? 0;
      const before = view.state.doc;
      // A story's edit is made at offsets that hold other content in the
      // body, which it must neither read nor change.
      const body = session.body();
      const outcome = await owned.run(view, target);
      if (place === VIEW_PLACE.story)
        expect(session.body().eq(body)).toBe(true);
      if (reason !== undefined) {
        expect(outcome).toEqual({ type: "refused", edit: owned.edit, reason });
        expect(view.state.doc).toBe(before);
        expect(reports).toEqual([reason]);
        return;
      }
      expect(outcome).toEqual({ type: "applied" });
      expect(view.state.doc.eq(before)).toBe(false);
      expect(view.state.doc.eq(session.held())).toBe(true);
      expect(reports).toEqual([]);
    } finally {
      session.close();
      releaseDom();
    }
  };

test.each(Object.entries(OWNED_EDITS))(
  "%s goes through the session's operations",
  expectOwnedEditIn(openBodySession, VIEW_PLACE.body),
);

test.failing.each(Object.entries(UNROUTED_OWNED_EDITS))(
  "%s goes through the session's operations",
  expectOwnedEditIn(openBodySession, VIEW_PLACE.body),
);

test.each(Object.entries(STORY_SESSIONS))(
  "a %s view follows the editor's read-only state on its next sync",
  (_story, open) => {
    const releaseDom = acquireHarnessDom();
    let readOnly = false;
    const session = open(() => readOnly);
    try {
      expect(session.view.editable).toBe(true);
      readOnly = true;
      session.sync();
      expect(session.view.editable).toBe(false);
      readOnly = false;
      session.sync();
      expect(session.view.editable).toBe(true);
    } finally {
      session.close();
      releaseDom();
    }
  },
);

test.each(Object.entries(STORY_SESSIONS))(
  "a %s view holds the owned edits' control and link",
  (_story, open) => {
    const releaseDom = acquireHarnessDom();
    const session = open();
    try {
      const names: string[] = [];
      session.view.state.doc.descendants((node) => {
        names.push(node.isText ? (node.text ?? "") : node.type.name);
      });
      expect(names).toContain("link");
      expect(names).toContain("blockSdt");
    } finally {
      session.close();
      releaseDom();
    }
  },
);

for (const [story, open] of Object.entries(STORY_SESSIONS)) {
  test.each(Object.entries(OWNED_EDITS))(
    `%s goes through the session's operations on a ${story} view`,
    expectOwnedEditIn(open, VIEW_PLACE.story),
  );
  test.failing.each(Object.entries(UNROUTED_OWNED_EDITS))(
    `%s goes through the session's operations on a ${story} view`,
    expectOwnedEditIn(open, VIEW_PLACE.story),
  );
}

const EDIT_SESSIONS = { body: openBodySession, ...STORY_SESSIONS } as const;

test.each(
  Object.entries(EDIT_SESSIONS).flatMap(([place, open]) =>
    Object.entries(OWNED_EDITS).map(
      ([name, owned]) => [name, place, open, owned] as const,
    ),
  ),
)(
  "%s made in a read-only %s view is refused as not editable and reported once",
  async (
    _name: string,
    _place: string,
    open: OpenSession,
    owned: OwnedEdit,
  ) => {
    const releaseDom = acquireHarnessDom();
    let readOnly = false;
    const session = open(() => readOnly);
    try {
      const { view, reports } = session;
      const target = owned.prepare?.(view) ?? 0;
      readOnly = true;
      const before = view.state.doc;
      const outcome = await owned.run(view, target);
      expect(outcome).toEqual({
        type: "refused",
        edit: owned.edit,
        reason: { condition: CANONICAL_CONDITION.notEditable },
      });
      expect(view.state.doc).toBe(before);
      expect(reports.length + session.readOnlyAttempts()).toBe(1);
    } finally {
      session.close();
      releaseDom();
    }
  },
);

test.each(Object.entries(STORY_SESSIONS))(
  "the registry's undo and redo step the session's journal in a %s view",
  (_story, open) => {
    const releaseDom = acquireHarnessDom();
    const session = open();
    try {
      const { view, reports } = session;
      const original = view.state.doc;
      expect(replaceSelectionWithSymbol(view, "§")).toEqual({
        type: "applied",
      });
      const edited = view.state.doc;
      expect(executeEditorCommand(view, undoCommand())).toBe(true);
      expect(view.state.doc.eq(original)).toBe(true);
      expect(session.held().eq(original)).toBe(true);
      expect(executeEditorCommand(view, redoCommand())).toBe(true);
      expect(view.state.doc.eq(edited)).toBe(true);
      expect(session.held().eq(edited)).toBe(true);
      expect(reports).toEqual([]);
    } finally {
      session.close();
      releaseDom();
    }
  },
);

test("a picture file pasted on its own goes to the picture insert, which reports a file it cannot show", async () => {
  const releaseDom = acquireHarnessDom();
  const host = document.createElement("div");
  document.body.append(host);
  const reports: { message: string; ground: CanonicalRefusalGround }[] = [];
  const manager = createHiddenEditorManager(
    minimalDeps(host, {
      onSessionRefusal: (message, ground) => reports.push({ message, ground }),
    }),
  );
  try {
    manager.ensureView();
    const view = manager.getView() ?? panic("No editor view");
    const before = view.state.doc;
    const file = new File(
      [new TextEncoder().encode("plain text")],
      "notes.png",
      {
        type: "image/png",
      },
    );
    const event = new ClipboardEvent("paste");
    Object.defineProperty(event, "clipboardData", {
      value: { files: [file], types: ["Files"], getData: () => "" },
    });
    expect(
      view.someProp("handlePaste", (handle) =>
        handle(view, event, Slice.empty),
      ),
    ).toBe(true);
    for (let tick = 0; tick < 100 && reports.length === 0; tick += 1)
      await new Promise((resolve) => setTimeout(resolve, 0));
    expect(reports).toHaveLength(1);
    expect(reports[0]?.ground).toEqual({
      condition: CANONICAL_CONDITION.invalidRequest,
    });
    expect(reports[0]?.message).toContain("not a picture");
    expect(view.state.doc).toBe(before);
  } finally {
    manager.destroyView();
    host.remove();
    releaseDom();
  }
});

test("a picture pasted before another document opens is refused, not put in that document", async () => {
  const releaseDom = acquireHarnessDom();
  const host = document.createElement("div");
  document.body.append(host);
  let source = createEmptyDocument({ initialText: "First" });
  let identity = "first";
  const reports: CanonicalRefusalGround[] = [];
  const manager = createHiddenEditorManager(
    minimalDeps(host, {
      getDocument: () => source,
      getDocumentContext: () => source,
      getDocumentIdentity: () => identity,
      onSessionRefusal: (_message, ground) => reports.push(ground),
    }),
  );
  try {
    manager.ensureView();
    const view = manager.getView() ?? panic("No editor view");
    const bytes = Uint8Array.from(
      atob(PIXEL.slice(PIXEL.indexOf(",") + 1)),
      (character) => character.charCodeAt(0),
    );
    const event = new ClipboardEvent("paste");
    Object.defineProperty(event, "clipboardData", {
      value: {
        files: [new File([bytes], "pixel.png", { type: "image/png" })],
        types: ["Files"],
        getData: () => "",
      },
    });
    expect(
      view.someProp("handlePaste", (handle) =>
        handle(view, event, Slice.empty),
      ),
    ).toBe(true);
    source = createEmptyDocument({ initialText: "Second" });
    identity = "second";
    manager.syncExternalDocument();
    const opened = view.state.doc;
    expect(opened.textContent).toBe("Second");
    for (let tick = 0; tick < 100 && reports.length === 0; tick += 1)
      await new Promise((resolve) => setTimeout(resolve, 0));
    expect(reports).toEqual([{ condition: CANONICAL_CONDITION.stale }]);
    expect(view.state.doc).toBe(opened);
  } finally {
    manager.destroyView();
    host.remove();
    releaseDom();
  }
});
