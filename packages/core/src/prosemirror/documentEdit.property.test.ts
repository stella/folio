import { panic } from "better-result";
import { expect, test } from "bun:test";
import fc from "fast-check";
import { EditorState, type Transaction } from "prosemirror-state";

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
  () => {
    assertProperty(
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
            DOCUMENT_EDIT_KIND.hostTransaction,
          );
          switch (gate) {
            // A refused no-op is refused, not unchanged.
            case GATE.refuse:
              expect(outcome).toEqual({
                type: "refused",
                edit: DOCUMENT_EDIT_KIND.hostTransaction,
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
