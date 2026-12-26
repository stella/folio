import { panic } from "better-result";
import { expect, test } from "bun:test";
import * as fc from "fast-check";
import {
  EditorState,
  TextSelection,
  type Transaction,
} from "prosemirror-state";
import { EditorView } from "prosemirror-view";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { CANONICAL_CONDITION } from "../types/canonicalCapabilities";
import { DOCUMENT_EDIT_KIND } from "../types/documentEditKind";
import {
  decideDocumentEdit,
  dispatchDocumentEdit,
  documentEditOf,
  type DocumentEditView,
  executeDocumentEdit,
} from "./documentEdit";
import { schema } from "./schema";

const GATE = {
  accept: "accept",
  rewrite: "rewrite",
  refuse: "refuse",
} as const;
type Gate = (typeof GATE)[keyof typeof GATE];

const REASON = { condition: CANONICAL_CONDITION.hostTransaction };

/**
 * A view whose gate decides each labelled transaction: applies it, applies a
 * different one in its place, or drops it.
 */
const gatedView = (text: string, gate: Gate): DocumentEditView => {
  const paragraph = schema.nodes["paragraph"];
  if (paragraph === undefined) return panic("No paragraph node");
  let state = EditorState.create({
    schema,
    doc: schema.node("doc", null, [
      paragraph.create(null, text ? schema.text(text) : null),
    ]),
  });
  const view: DocumentEditView = {
    get state() {
      return state;
    },
    dispatch: (transaction: Transaction) => {
      if (documentEditOf(transaction) === undefined) {
        state = state.apply(transaction);
        return;
      }
      switch (gate) {
        case GATE.accept:
          decideDocumentEdit(transaction, { type: "accepted" });
          state = state.apply(transaction);
          return;
        case GATE.rewrite:
          decideDocumentEdit(transaction, { type: "accepted" });
          state = state.apply(state.tr.insertText("rewritten", 1));
          return;
        case GATE.refuse:
          decideDocumentEdit(transaction, { type: "refused", reason: REASON });
          return;
        default:
          gate satisfies never;
          panic("Unknown gate");
      }
    },
  };
  return view;
};

test(
  "an outcome is the gate's decision; the document only tells applied from unchanged",
  async () => {
    await assertProperty(
      fc.property(
        fc.string({ maxLength: 12 }).filter((text) => !/[\r\n]/u.test(text)),
        fc.constantFrom(...Object.values(GATE)),
        fc.option(fc.string({ minLength: 1, maxLength: 6 }), { nil: null }),
        (text, gate, inserted) => {
          const view = gatedView(text, gate);
          const before = view.state.doc;
          const transaction =
            inserted === null
              ? view.state.tr
              : view.state.tr.insertText(inserted, 1);
          const outcome = dispatchDocumentEdit(
            view,
            transaction,
            DOCUMENT_EDIT_KIND.insertSymbol,
          );
          switch (gate) {
            // A refused no-op is refused, not unchanged.
            case GATE.refuse:
              expect(outcome).toEqual({
                type: "refused",
                edit: DOCUMENT_EDIT_KIND.insertSymbol,
                reason: REASON,
              });
              expect(view.state.doc).toBe(before);
              return;
            // The gate applied another transaction in its place: still applied.
            case GATE.rewrite:
              expect(outcome).toEqual({ type: "applied" });
              return;
            case GATE.accept:
              expect(outcome).toEqual(
                inserted === null ? { type: "unchanged" } : { type: "applied" },
              );
              return;
            default:
              gate satisfies never;
          }
        },
      ),
      {
        id: "an outcome is the gate's decision; the document only tells applied from unchanged",
        numRuns: 200,
      },
    );
  },
  propertyTestTimeout(5_000),
);

test("a document change a view without a gate drops is refused, not unchanged", () => {
  const paragraph = schema.nodes["paragraph"];
  if (paragraph === undefined) return panic("No paragraph node");
  const state = EditorState.create({
    schema,
    doc: schema.node("doc", null, [paragraph.create()]),
  });
  const view: DocumentEditView = { state, dispatch: () => {} };
  expect(
    dispatchDocumentEdit(
      view,
      state.tr.insertText("lost", 1),
      DOCUMENT_EDIT_KIND.insertSymbol,
    ),
  ).toEqual({
    type: "refused",
    edit: DOCUMENT_EDIT_KIND.insertSymbol,
    reason: { condition: CANONICAL_CONDITION.internal },
  });
});

test("a command that changes the document and then moves the selection reports applied", () => {
  const releaseDom = acquireHarnessDom();
  const paragraph = schema.nodes["paragraph"];
  if (paragraph === undefined) return panic("No paragraph node");
  const host = document.createElement("div");
  document.body.append(host);
  const view = new EditorView(host, {
    state: EditorState.create({
      schema,
      doc: schema.node("doc", null, [paragraph.create()]),
    }),
  });
  try {
    const before = view.state.doc;
    const outcome = executeDocumentEdit(
      view,
      DOCUMENT_EDIT_KIND.insertSymbol,
      (_state, dispatch, commandView) => {
        if (dispatch === undefined || commandView === undefined) return true;
        dispatch(commandView.state.tr.insertText("§", 1));
        dispatch(
          commandView.state.tr.setSelection(
            TextSelection.create(commandView.state.doc, 1),
          ),
        );
        return true;
      },
    );
    expect(outcome).toEqual({ type: "applied" });
    expect(view.state.doc.eq(before)).toBe(false);
  } finally {
    view.destroy();
    host.remove();
    releaseDom();
  }
});

const COMMAND_STEP = { insert: "insert", select: "select" } as const;

test(
  "an edit with no command owner is applied when any of its steps changed the document",
  async () => {
    const releaseDom = acquireHarnessDom();
    try {
      await assertProperty(
        fc.property(
          fc.array(fc.constantFrom(...Object.values(COMMAND_STEP)), {
            minLength: 1,
            maxLength: 6,
          }),
          (steps) => {
            const paragraph =
              schema.nodes["paragraph"] ?? panic("No paragraph node");
            const host = document.createElement("div");
            document.body.append(host);
            const view = new EditorView(host, {
              state: EditorState.create({
                schema,
                doc: schema.node("doc", null, [paragraph.create()]),
              }),
            });
            try {
              const outcome = executeDocumentEdit(
                view,
                DOCUMENT_EDIT_KIND.insertSymbol,
                (_state, dispatch, commandView) => {
                  if (dispatch === undefined || commandView === undefined)
                    return true;
                  for (const step of steps) {
                    const { tr, doc } = commandView.state;
                    switch (step) {
                      case COMMAND_STEP.insert:
                        dispatch(tr.insertText("§", 1));
                        break;
                      case COMMAND_STEP.select:
                        dispatch(tr.setSelection(TextSelection.create(doc, 1)));
                        break;
                      default:
                        step satisfies never;
                        return panic("Unknown command step");
                    }
                  }
                  return true;
                },
              );
              expect(outcome).toEqual({
                type: steps.includes(COMMAND_STEP.insert)
                  ? "applied"
                  : "unchanged",
              });
            } finally {
              view.destroy();
              host.remove();
            }
          },
        ),
        {
          id: "an edit with no command owner is applied when any of its steps changed the document",
          numRuns: 50,
        },
      );
    } finally {
      releaseDom();
    }
  },
  propertyTestTimeout(10_000),
);
