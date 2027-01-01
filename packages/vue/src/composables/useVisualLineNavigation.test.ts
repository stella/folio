import { afterAll, beforeAll, expect, test } from "bun:test";
import {
  EditorState,
  TextSelection,
  type Transaction,
} from "prosemirror-state";
import type { EditorView } from "prosemirror-view";
import { ref } from "vue";

import { schema } from "@stll/folio-core/prosemirror/schema";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { useVisualLineNavigation } from "./useVisualLineNavigation";

let releaseDom: ReturnType<typeof acquireHarnessDom>;
beforeAll(() => {
  releaseDom = acquireHarnessDom();
});
afterAll(() => releaseDom());

/** A value of its marker `[5, 14)` on three lines: its start, its middle, its end. */
const pages = (): HTMLDivElement => {
  const container = document.createElement("div");
  container.innerHTML = `<div class="layout-page-content"><div class="layout-paragraph" data-pm-start="0" data-pm-end="20">${[
    ["first", "start"],
    ["middle", "none"],
    ["last", "end"],
  ]
    .map(
      ([text, shows]) =>
        `<div class="layout-line"><span class="layout-run-text folio-template-preview-run" data-pm-start="5" data-pm-end="14" data-template-preview-end="${shows}">${text}</span></div>`,
    )
    .join("")}</div></div>`;
  document.body.append(container);
  return container;
};

const viewAt = (position: number) => {
  const doc = schema.node("doc", null, [
    schema.node("paragraph", null, [schema.text("one two three four")]),
  ]);
  const view = {
    state: EditorState.create({
      doc,
      selection: TextSelection.create(doc, position),
    }),
    dispatch: (transaction: Transaction) => {
      view.state = view.state.apply(transaction);
    },
  };
  return view;
};

test("Home and End keep to the end of a wrapped value their line shows", () => {
  const container = pages();
  const { handlePMKeyDown } = useVisualLineNavigation(ref(container), () => {});
  for (const position of [5, 14]) {
    for (const key of ["Home", "End"]) {
      const view = viewAt(position);
      // SAFETY: the handler reads the state and dispatches, nothing else.
      const handled = handlePMKeyDown(
        view as unknown as EditorView,
        new KeyboardEvent("keydown", { key }),
      );
      expect({ key, handled, head: view.state.selection.head }).toEqual({
        key,
        handled: true,
        head: position,
      });
    }
  }
  container.remove();
});
