import { panic } from "better-result";
import { expect, test } from "bun:test";
import fc from "fast-check";
import { Fragment, Slice } from "prosemirror-model";
import { Plugin } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

import { DOCUMENT_OP_TYPES } from "@stll/docx-core/ops";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { applySuggestions } from "../ai-suggestions/apply";
import { removeHyperlinkAtCursor } from "../prosemirror/commands/hyperlink";
import { applyImageTransform } from "../prosemirror/commands/image";
import { pastePlainTextSlice } from "../prosemirror/commands/pastePlainText";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import {
  dispatchDocumentEdit,
  type DocumentEditOutcome,
} from "../prosemirror/documentEdit";
import {
  commitImageAttrs,
  commitImageInlineMove,
} from "../prosemirror/imageCommit";
import { templateDirectivesKey } from "../prosemirror/plugins/templateDirectives";
import { singletonManager } from "../prosemirror/schema";
import { CANONICAL_CONDITION } from "../types/canonicalCapabilities";
import type { CanonicalRefusalGround } from "../types/canonicalCapabilities";
import {
  DOCUMENT_EDIT_KIND,
  type DocumentEditKind,
} from "../types/documentEditKind";
import { createEmptyDocument } from "../utils/createDocument";
import { CanonicalSessionRefusalError } from "./canonicalSessionRefusalError";
import { createHeaderFooterEditorManager } from "./headerFooterEditorManager";
import {
  createHiddenEditorManager,
  type HiddenEditorManager,
  type HiddenEditorManagerDeps,
} from "./hiddenEditorManager";

/** An edit as its owner makes it, and the gate's expected decision. */
type ListedEdit = {
  edit: DocumentEditKind;
  run: (view: EditorView, manager: HiddenEditorManager) => DocumentEditOutcome;
  /** What the body's gate does with it: refuse it, or take it as a session paste. */
  expected: "refused" | "applied";
};

const LISTED_EDITS = {
  insertSymbol: {
    edit: DOCUMENT_EDIT_KIND.insertSymbol,
    expected: "refused",
    run: (view) =>
      dispatchDocumentEdit(
        view,
        view.state.tr.insertText("§"),
        DOCUMENT_EDIT_KIND.insertSymbol,
      ),
  },
  insertPicture: {
    edit: DOCUMENT_EDIT_KIND.insertPicture,
    expected: "refused",
    run: (view) => {
      const image = view.state.schema.nodes["image"] ?? panic("No image node");
      return dispatchDocumentEdit(
        view,
        view.state.tr.replaceSelectionWith(image.create({ src: "x.png" })),
        DOCUMENT_EDIT_KIND.insertPicture,
      );
    },
  },
  // The caller names a picture the document does not hold there.
  pictureLayout: {
    edit: DOCUMENT_EDIT_KIND.pictureLayout,
    expected: "refused",
    run: (view) => applyImageTransform(view, 1, "rotateCW"),
  },
  pictureMove: {
    edit: DOCUMENT_EDIT_KIND.pictureLayout,
    expected: "refused",
    run: (view) => {
      const outcome = commitImageInlineMove(view, 1, 3);
      return outcome.type === "applied" ? { type: "applied" } : outcome;
    },
  },
  hyperlink: {
    edit: DOCUMENT_EDIT_KIND.hyperlink,
    expected: "refused",
    run: (view) => removeHyperlinkAtCursor(view, { popupHref: undefined }),
  },
  suggestions: {
    edit: DOCUMENT_EDIT_KIND.suggestions,
    expected: "refused",
    run: (view) =>
      applySuggestions({
        view,
        suggestions: [
          {
            id: "s",
            topic: "Text",
            severity: "style",
            status: "pending",
            rationale: "Edit",
            range: { from: 1, to: 2 },
            originalText: view.state.doc.textBetween(1, 2),
            suggestedText: "Z",
            contextBefore: "",
            contextAfter: view.state.doc.textBetween(2, 4),
          },
        ],
        mode: "direct",
        author: "Reviewer",
      }).outcome,
  },
  hostTransaction: {
    edit: DOCUMENT_EDIT_KIND.hostTransaction,
    expected: "refused",
    run: (view, manager) =>
      manager.api.dispatch(view.state.tr.insertText("host")),
  },
  // The body owns plain-text paste through its session.
  replacePicture: {
    edit: DOCUMENT_EDIT_KIND.replacePicture,
    expected: "refused",
    run: (view) => {
      const image = view.state.schema.nodes["image"] ?? panic("No image node");
      return dispatchDocumentEdit(
        view,
        view.state.tr.replaceSelectionWith(image.create({ src: "y.png" })),
        DOCUMENT_EDIT_KIND.replacePicture,
      );
    },
  },
  // The caller names a picture the document does not hold there.
  pictureProperties: {
    edit: DOCUMENT_EDIT_KIND.pictureProperties,
    expected: "refused",
    run: (view) => {
      const outcome = commitImageAttrs(
        view,
        1,
        { alt: "A picture" },
        DOCUMENT_EDIT_KIND.pictureProperties,
      );
      return outcome.type === "applied" ? { type: "applied" } : outcome;
    },
  },
  contentControl: {
    edit: DOCUMENT_EDIT_KIND.contentControl,
    expected: "refused",
    run: (view) =>
      dispatchDocumentEdit(
        view,
        view.state.tr.insertText("value"),
        DOCUMENT_EDIT_KIND.contentControl,
      ),
  },
  plainTextPaste: {
    edit: DOCUMENT_EDIT_KIND.plainTextPaste,
    expected: "applied",
    run: (view) => {
      const slice = new Slice(
        Fragment.from(view.state.schema.text("pasted")),
        0,
        0,
      );
      return pastePlainTextSlice(view, slice);
    },
  },
} as const satisfies Record<string, ListedEdit>;

/** The listed edits a header editor's gate refuses as made outside its operations. */
const STORY_EDITS: readonly ListedEdit[] = [
  LISTED_EDITS.insertSymbol,
  LISTED_EDITS.insertPicture,
  LISTED_EDITS.suggestions,
];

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
  "every listed edit is shown or refused, the page holds the document, and each refusal is reported once",
  () => {
    const releaseDom = acquireHarnessDom();
    try {
      assertProperty(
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
                const outcome = listed.run(view, manager);
                expect(outcome.type).toBe(listed.expected);
                if (outcome.type === "refused") {
                  expect(outcome.edit).toBe(listed.edit);
                  expect(view.state.doc).toBe(before);
                  expect(reports.length).toBe(reported + 1);
                  expect(reports.at(-1)?.edit).toBe(listed.edit);
                  expect(reports.at(-1)?.ground).toEqual(outcome.reason);
                } else {
                  expect(reports.length).toBe(reported);
                }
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
          id: "every listed edit is shown or refused, the page holds the document, and each refusal is reported once",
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
    // A template plugin is the kind a body editor lets append transactions.
    const appending = new Plugin({
      key: templateDirectivesKey.createKey(),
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
  () => {
    const releaseDom = acquireHarnessDom();
    try {
      assertProperty(
        fc.property(
          fc.array(fc.tuple(fc.boolean(), fc.constantFrom(...STORY_EDITS)), {
            minLength: 1,
            maxLength: 8,
          }),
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
                const outcome = listed.run(header, manager);
                expect(outcome).toEqual({
                  type: "refused",
                  edit: listed.edit,
                  reason: {
                    condition: readOnly
                      ? CANONICAL_CONDITION.notEditable
                      : CANONICAL_CONDITION.hostTransaction,
                  },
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
