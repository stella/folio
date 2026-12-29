import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { act, createRef } from "react";
import { createRoot } from "react-dom/client";

import { panic } from "better-result";
import { afterAll, expect, test } from "bun:test";
import { TextSelection } from "prosemirror-state";
import { CellSelection } from "prosemirror-tables";
import { IntlProvider } from "use-intl";

import {
  mergeTable,
  reviewBody,
  words,
} from "@stll/folio-core/__tests__/caretReview";
import { getTrackedChangesFromDoc } from "@stll/folio-core/ai-edits/read";
import { createCanonicalSession } from "@stll/folio-core/canonical/canonicalSession";
import { resolveCanonicalReviewRange } from "@stll/folio-core/controller/canonicalReview";
import { openCanonicalDocx } from "@stll/folio-core/docx/canonicalSessionInput";
import { getFolioMessages } from "@stll/folio-core/i18n/messages";
import type { Document } from "@stll/folio-core/types/document";

import { itemAt } from "../../../../test/itemAt";
import { actUntil } from "./actUntil.test-support";
import { DocxEditor } from "./DocxEditor";
import type { DocxEditorRef } from "./DocxEditor.props";

const previousActEnvironment = Reflect.get(
  globalThis,
  "IS_REACT_ACT_ENVIRONMENT",
);
Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", true);
afterAll(() => {
  Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", previousActEnvironment);
  GlobalRegistrator.unregister();
});

function hostReports() {
  const reported: Document[] = [];
  return {
    reported,
    onChange: (document: Document) => reported.push(document),
  };
}

async function check(
  xml: string,
  decision: "Accept" | "Reject",
  place: string,
  left: number[],
  locked = false,
) {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  const bytes = await reviewBody(xml);
  const { reported, onChange } = hostReports();
  const find = (name: string) =>
    document.querySelector<HTMLButtonElement>(`button[aria-label="${name}"]`);
  /** The button, in the bar or in its "…" popup. */
  const button = async (name: string) => {
    // The bar loads after the document shows, and the popup after its click.
    await actUntil(
      () => find(name) !== null || find("More formatting") !== null,
    );
    if (find(name) === null) {
      await actUntil(() => (find(name) ?? find("More formatting")) !== null);
    }
    if (find(name) === null) {
      await act(async () => find("More formatting")?.click());
      await actUntil(() => find(name) !== null);
    }
    return find(name) ?? panic(`Expected the "${name}" button`);
  };
  try {
    await act(async () =>
      root.render(
        <IntlProvider
          locale="en"
          timeZone="UTC"
          messages={getFolioMessages("en")}
        >
          <DocxEditor
            accessibleName="Document editor"
            documentBuffer={bytes}
            onChange={onChange}
            ref={editor}
          />
        </IntlProvider>,
      ),
    );
    await act(async () => editor.current?.ensureEditorView({ focus: false }));
    await actUntil(() => !!editor.current?.getEditor()?.getView());
    const held = editor.current ?? panic("Expected the mounted editor");
    const view =
      held.getEditor()?.getView() ?? panic("Expected the body's view");
    const api = held.getEditor() ?? panic("Expected editor");
    const start = api.getCanonicalDocument();
    const changes = () => getTrackedChangesFromDoc(view.state.doc);
    const records = () => {
      const table = api.getCanonicalDocument()?.package.document.content.at(0);
      if (table?.type !== "table") return [];
      return table.rows.map((row) => itemAt(row.cells, 0).structuralChange);
    };
    const before = JSON.stringify(records());
    const { doc } = view.state;
    const cells: number[] = [];
    let caret = 0;
    doc.descendants((node, pos) => {
      if (node.type.name === "tableCell") cells.push(pos);
      if (node.text === (place === "span" ? "Blue" : place)) caret = pos + 1;
      if (place === "next" && node.text === "Amber") caret = pos + 1;
    });
    let selection = caret
      ? TextSelection.create(doc, caret, place === "span" ? caret + 1 : caret)
      : CellSelection.create(
          doc,
          itemAt(cells, place === "all" ? 0 : 2),
          itemAt(cells, place === "all" ? 4 : 2),
        );
    if (place === "drag" || place === "row" || place === "table") {
      const last = place === "row" ? 1 : cells.length - 1;
      const end = itemAt(cells, last);
      const cell = doc.nodeAt(end) ?? panic("Expected last cell");
      selection = TextSelection.create(
        doc,
        itemAt(cells, 0) + 2,
        end + cell.nodeSize - 2,
      );
    }
    await act(async () => view.dispatch(view.state.tr.setSelection(selection)));
    if (place === "next") {
      const next = await button("Next Change");
      await act(async () => next.click());
      const { from, to } = view.state.selection;
      expect(doc.textBetween(from, to)).toBe("Blue");
    }
    const tool = await button(decision + " Change");
    const priorReports = reported.length;
    if (locked) {
      expect(tool.getAttribute("aria-disabled")).toBe("true");
      await act(async () => tool.click());
      expect(api.getCanonicalDocument()).toEqual(start);
      return;
    }
    if (
      place === "drag" ||
      place === "row" ||
      place === "table" ||
      place === "Amber"
    ) {
      expect(
        changes()
          .map((c) => c.id)
          .sort((a, b) => a - b),
      ).toEqual(left);
      expect(tool.disabled).toBe(true);
      await act(async () => tool.click());
      expect(api.getCanonicalDocument()).toEqual(start);
      return;
    }
    if (!caret) {
      expect(tool.disabled).toBe(true);
      await act(async () => {
        expect(
          resolveCanonicalReviewRange({
            editor: api,
            selection,
            resolution: decision === "Accept" ? "accept" : "reject",
          }),
        ).toBe(true);
      });
    } else {
      expect(tool.disabled).toBe(false);
      await act(async () => tool.click());
    }
    expect(
      changes()
        .map((c) => c.id)
        .sort((a, b) => a - b),
    ).toEqual(left);
    if (left.includes(11)) expect(JSON.stringify(records())).toBe(before);
    if (place === "Blue" && cells.length) {
      await actUntil(() => reported.length > priorReports);
      expect(reported.length).toBeGreaterThan(priorReports);
      expect(itemAt(reported, -1).package.document.content).toEqual(
        api.getCanonicalDocument()?.package.document.content ??
          panic("Expected canonical content"),
      );
      if (decision === "Accept") {
        const current = view.state.doc;
        const end = itemAt(cells, 4);
        const cell = current.nodeAt(end) ?? panic("Expected last cell");
        await act(async () =>
          view.dispatch(
            view.state.tr.setSelection(
              TextSelection.create(
                current,
                itemAt(cells, 0) + 2,
                end + cell.nodeSize - 2,
              ),
            ),
          ),
        );
        expect((await button("Accept Change")).disabled).toBe(true);
      }
      expect(view.state.doc.textContent.includes("Blue")).toBe(
        decision === "Accept",
      );
      await act(async () => {
        const saved = (await held.save()) ?? panic("Expected saved changes");
        const reopened = createCanonicalSession(
          (await openCanonicalDocx(saved)).unwrap().document,
        ).unwrap();
        expect(
          getTrackedChangesFromDoc(reopened.projection.doc)
            .map((c) => c.id)
            .sort((a, b) => a - b),
        ).toEqual(left);
        expect(reopened.projection.doc.textContent).toEqual(
          view.state.doc.textContent,
        );
      });
    }
    await act(async () => {
      expect(held.undo()).toBe(true);
    });
    expect(api.getCanonicalDocument()).toEqual(start);
  } finally {
    await act(async () => root.unmount());
    container.remove();
  }
}
for (const decision of ["Accept", "Reject"] as const) {
  for (const [place, left] of [
    ["Blue", [10, 11, 12]],
    ["span", [10, 11, 12]],
    ["next", [10, 11, 12]],
    ["part", [10, 11, 12]],
    ["all", []],
    ["Amber", [10, 11, 12, 25]],
  ] as const)
    test(decision + " at " + place, async () =>
      check(mergeTable(), decision, place, [...left]),
    );
  test(decision + " ordinary insertion", async () =>
    check("<w:p>" + itemAt(words, 0).xml + "</w:p>", decision, "Blue", []),
  );
}
const lockedControl = (content: string) =>
  `<w:sdt><w:sdtPr><w:id w:val="100"/><w:lock w:val="contentLocked"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
for (const decision of ["Accept", "Reject"] as const) {
  test(decision + " respects the lock on the word inside a merge", async () => {
    const table = mergeTable().replace(/<w:ins .*?<\/w:ins>/u, lockedControl);
    await check(table, decision, "Blue", [10, 11, 12, 25], true);
  });
  test(
    decision + " leaves a locked control in another merge cell alone",
    async () => {
      const table = mergeTable().replace(
        "<w:r><w:t>Amber</w:t></w:r>",
        lockedControl,
      );
      await check(table, decision, "Blue", [10, 11, 12]);
    },
  );
}
test("a drag starting in unchanged text keeps the merge button disabled", async () => {
  await check(mergeTable(), "Accept", "drag", [10, 11, 12, 25]);
});
for (const place of ["row", "table"]) {
  test(
    "a drag across a " + place + " property change keeps the bar disabled",
    async () => {
      const tag = place === "row" ? "tr" : "tbl";
      const property =
        place === "row"
          ? "<w:cantSplit/>"
          : '<w:tblW w:w="5000" w:type="dxa"/>';
      const props = `<w:${tag}Pr>${property}<w:${tag}PrChange w:id="50" w:author="Reviewer"><w:${tag}Pr/></w:${tag}PrChange></w:${tag}Pr>`;
      const xml = mergeTable(true)
        .replace(/<w:cellMerge [^>]+\/>/gu, "")
        .replace(`<w:${tag}>`, `<w:${tag}>` + props);
      await check(xml, "Accept", place, [25, 50]);
    },
  );
}
