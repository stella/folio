import { expect, test } from "bun:test";
import { EditorState } from "prosemirror-state";
import { CellSelection } from "prosemirror-tables";

import { itemAt } from "../../../../test/itemAt";
import { mergeTable, reviewBody, words } from "../__tests__/caretReview";
import {
  getTrackedChangeGroupIdsFromDoc,
  getTrackedChangesFromDoc,
} from "../ai-edits/read";
import { createCanonicalSession } from "../canonical/canonicalSession";
import { openCanonicalDocx } from "../docx/canonicalSessionInput";
import { expectTableCellAttrs } from "../prosemirror/attrs";
import { findChangeAtPosition } from "../prosemirror/projectionReview";
import { findAIEditRevisionRange } from "../prosemirror/revisionRangeQueries";
import { readModel } from "../types/documentModel";
import { resolveCanonicalReviewRange } from "./canonicalReview";

async function open(xml: string, shared?: "word" | "split") {
  const session = createCanonicalSession(
    (await openCanonicalDocx(await reviewBody(xml))).unwrap().document,
  ).unwrap();
  let state = EditorState.create({ doc: session.projection.doc });
  // Import assigns distinct ids. Exercise the shared-id projection directly.
  if (shared) {
    const tr = state.tr;
    state.doc.descendants((node, pos) => {
      if (shared === "word" && node.text === "Blue") {
        const mark = itemAt(node.marks, 0);
        tr.addMark(
          pos,
          pos + node.nodeSize,
          mark.type.create({ ...mark.attrs, revisionId: 25 }),
        );
      }
      if (
        shared === "split" &&
        node.type.name === "tableCell" &&
        node.textContent === "Blue"
      ) {
        const marker = expectTableCellAttrs(node).cellMarker;
        if (marker)
          tr.setNodeAttribute(pos, "cellMarker", {
            ...marker,
            info: { ...marker.info, revisionId: 10 },
          });
      }
    });
    state = state.apply(tr);
  }
  const at = (word: string) => {
    let pos = 0;
    state.doc.descendants((node, p) => {
      if (!pos && node.text === word) pos = p + 1;
    });
    expect(pos).toBeGreaterThan(0);
    return pos;
  };
  const resolve = (selection: { from: number; to: number }) => {
    let result: number[] = [];
    const editor = {
      getCanonicalDocument: () => readModel(session.document),
      getState: () => state,
      resolveCanonicalRevisions: (members: readonly number[]) => {
        result = [...members];
        return true;
      },
    };
    resolveCanonicalReviewRange({ editor, selection, resolution: "accept" });
    return result.toSorted((a, b) => a - b);
  };
  const ids = (from: number, to = from) => resolve({ from, to });
  return { at, ids, resolve, state };
}
for (const split of [true, false]) {
  test(
    "cell action stays separate from the inner insertion, split=" + split,
    async () => {
      const { at, ids, state } = await open(mergeTable(split));
      const from = at("Blue");
      expect(ids(from)).toEqual([25]);
      expect(ids(from, from + 1)).toEqual([25]);
      expect(ids(at("Amber"))).toEqual([10]);
      for (let pos = 0; pos <= state.doc.content.size; pos++) {
        const main = originalIds(state, pos);
        expect(ids(pos), "position " + pos).toEqual(
          main.includes(25) ? main.filter((id) => id !== 11) : main,
        );
      }
      expect(ids(0, state.doc.content.size)).toEqual([10, 11, 12, 25]);
    },
  );
}
test("a second table with the same author and time stays separate", async () => {
  const { at, ids } = await open(
    mergeTable() + "<w:p/>" + mergeTable(false, 40),
  );
  expect(ids(0, at("End"))).toEqual([10, 11, 12, 25, 40, 41, 42]);
  expect(ids(0, at("Coral") + "Coral".length + 2)).toEqual([10, 11, 12, 25]);
});

for (const [name, replacement] of [
  ["author", 'w:author="Other" w:date="2025-01-02T03:04:05Z" w:vMerge="cont"'],
  ["date", 'w:author="Reviewer" w:date="2025-01-02T03:04:06Z" w:vMerge="cont"'],
  [
    "restart",
    'w:author="Reviewer" w:date="2025-01-02T03:04:05Z" w:vMerge="rest"',
  ],
] as const)
  test("a different " + name + " separates adjacent cells", async () => {
    const { at, ids } = await open(
      mergeTable().replace(/w:id="11" [^/]+/u, 'w:id="11" ' + replacement),
    );
    expect(ids(0, at("Blue") - 1)).toEqual([10]);
  });

// The bar first expands the caret to the mark it touches. At a shared
// edge this picks a side before asking which changes overlap that side.
function originalIds(state: EditorState, position: number) {
  const { from, to } = findChangeAtPosition(state, position, position);
  const ids = new Set<number>();
  for (const change of getTrackedChangesFromDoc(state.doc)) {
    const group = getTrackedChangeGroupIdsFromDoc(state.doc, change.id);
    const range = findAIEditRevisionRange(state, group);
    if (!range) continue;
    const hit =
      from === to
        ? range.from <= from && range.to >= to
        : range.from < to && range.to > from;
    if (hit) for (const id of group) ids.add(id);
  }
  return [...ids].sort((a, b) => a - b);
}

const by = 'w:author="Guest" w:date="2025-01-02T03:04:05Z"';
const run = (text: string, style = "") =>
  `<w:r>${style}<w:t>${text}</w:t></w:r>`;
const addition = (id: number, text: string, author = by) =>
  `<w:ins w:id="${id}" ${author}>${text}</w:ins>`;
const removal = `<w:del w:id="1" ${by}><w:r><w:delText>Old</w:delText></w:r></w:del>`;
const replacement = addition(2, run("Newer"));
const bold = addition(3, run("Bold", "<w:rPr><w:b/></w:rPr>"));
const paragraph = (inside: string) => `<w:p>${inside}</w:p>`;
const fresh = (id: number) =>
  paragraph(
    `<w:pPr><w:rPr><w:ins w:id="${id + 1}" ${by}/></w:rPr></w:pPr>` +
      addition(id, run("Fresh")),
  );
for (const [name, xml] of Object.entries({
  ordinary: paragraph(addition(25, run("Blue"))),
  nestedDeletion: paragraph(itemAt(words, 1).xml),
  nestedFormatting: paragraph(itemAt(words, 2).xml),
  sameSpan: paragraph(
    `<w:pPr><w:rPr><w:del w:id="1" ${by}/></w:rPr><w:pPrChange w:id="2" ${by}><w:pPr/></w:pPrChange></w:pPr>` +
      run("Peer"),
  ),
  adjacentRows: `<w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>${[1, 2].map((n) => `<w:tr><w:trPr><w:ins w:id="${n}" ${by}/></w:trPr><w:tc>${paragraph(run("Cell"))}</w:tc></w:tr>`).join("")}</w:tbl>`,
  replacement: paragraph(removal + replacement),
  reversed: paragraph(replacement + removal),
  adjacent: paragraph(replacement + addition(3, run("Two"))),
  styled: paragraph(replacement + bold),
  later: paragraph(
    replacement + addition(3, run("Two"), by.replace("04:05", "09:05")),
  ),
  marked: fresh(1),
  successive: fresh(1) + fresh(3),
  styledReplacement: paragraph(
    run("A") + removal + replacement + bold + run("Z"),
  ),
}))
  test("every caret position keeps its side in " + name, async () => {
    const { state, ids } = await open(xml);
    for (let pos = 0; pos <= state.doc.content.size; pos++)
      expect(ids(pos), "position " + pos).toEqual(originalIds(state, pos));
  });
test("an insertion repeated across two cells keeps its own target", async () => {
  const xml = mergeTable().replace(run("Amber"), addition(25, run("Amber")));
  const { at, ids } = await open(xml, "word");
  expect(ids(at("Amber"))).toEqual([25]);
  expect(ids(at("Blue"))).toEqual([25]);
});
test("dragging from first to last text position covers the cells between", async () => {
  const { at, ids } = await open(mergeTable(true));
  expect(ids(at("Amber") - 1, at("Coral") + 4)).toEqual([10, 11, 12, 25]);
});
test("a split with one shared id is covered one cell at a time", async () => {
  const { state, resolve } = await open(mergeTable(true), "split");
  const cells: number[] = [];
  state.doc.descendants((node, at) => {
    if (node.type.name === "tableCell") cells.push(at);
  });
  const selected = CellSelection.create(
    state.doc,
    itemAt(cells, 0),
    itemAt(cells, 4),
  );
  expect(resolve(selected)).toEqual([10, 12, 25]);
});
test("an empty cell between selected words is covered", async () => {
  const { at, ids } = await open(
    mergeTable(true).replace(/<w:ins .*?<\/w:ins>/u, ""),
  );
  expect(ids(at("Amber") - 1, at("Coral") + 4)).toEqual([10, 11, 12]);
});
test("a partial word leaves the empty merge continuations pending", async () => {
  const xml = mergeTable()
    .replace(/<w:ins .*?<\/w:ins>/u, "")
    .replace(run("Coral"), "");
  const { ids, at, state } = await open(xml);
  const pos = at("Amber");
  expect(originalIds(state, pos)).toEqual([10, 11, 12]);
  expect(ids(pos, pos + 1)).toEqual([]);
});

for (const [name, attribute, first] of [
  ["absent", "", [10]],
  ["empty", ' w:vMerge=""', [10]],
  ["original only", ' w:vMergeOrig="cont"', []],
] as const)
  test("merge continuation with " + name + " value", async () => {
    const xml = mergeTable().replace(' w:vMerge="cont"', attribute);
    const { at, ids } = await open(xml);
    const blue = at("Blue");
    expect(ids(blue)).toEqual([25]);
    expect(ids(blue, blue + 1)).toEqual([25]);
    expect(ids(at("Amber") - 1, at("Amber") + 4)).toEqual([...first]);
    expect(ids(at("Amber") - 1, at("Coral") + 4)).toEqual([10, 11, 12, 25]);
  });
