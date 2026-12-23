import { describe, expect, spyOn, test } from "bun:test";
import type { Node as PMNode } from "prosemirror-model";

import { renameBlockIds } from "../../__tests__/renameBlockIds";
import { paragraphNumberingReference } from "../../docx/numberingReference";
import * as listMarkerMod from "../../prosemirror/listMarker";
import { paragraphNumberingAttr } from "../../prosemirror/numberingAttr";
import { schema } from "../../prosemirror/schema";
import { ParagraphBlockCache } from "./paragraphBlockCache";
import { toFlowBlocks } from "./toFlowBlocks";

const makePara = (text: string, attrs?: Record<string, unknown>): PMNode =>
  schema.node("paragraph", attrs ?? null, text ? schema.text(text) : undefined);

const makeTable = (text: string): PMNode =>
  schema.node("table", null, [
    schema.node("tableRow", null, [
      schema.node("tableCell", null, [makePara(text)]),
    ]),
  ]);

const makeNumberedPara = (text: string, numId: number): PMNode =>
  makePara(text, {
    numPr: { kind: "reference", numId, ilvl: 0 },
    listMarkerTemplate: "%1.",
    listLevelNumFmts: ["decimal"],
    listLevelStarts: [1],
  });

const buildDoc = (): PMNode => {
  const children: PMNode[] = [];
  for (let i = 0; i < 60; i += 1) {
    children.push(makePara(`Body ${i}`));
    if (i % 6 === 0) children.push(makeNumberedPara(`Item ${i}`, 1));
    if (i % 10 === 0) children.push(makeTable(`Cell ${i}`));
  }
  return schema.node("doc", null, children);
};

describe("toFlowBlocks tail reuse across Enter, numbered Enter, and Backspace join", () => {
  test("Enter in an unnumbered paragraph reuses tail blocks with bounded list-counter clones", () => {
    const cache = new ParagraphBlockCache();
    const doc = buildDoc();
    toFlowBlocks(doc, { paragraphBlocks: cache });

    // Split paragraph 5 into two paragraphs (block count +1).
    const children: PMNode[] = [];
    for (let i = 0; i < doc.childCount; i += 1) {
      if (i === 5) {
        children.push(makePara("Body split A"));
        children.push(makePara("Body split B"));
      } else {
        children.push(doc.child(i));
      }
    }
    const nextDoc = schema.node("doc", null, children);

    const clones = spyOn(listMarkerMod, "cloneListCounterState");
    try {
      const incremental = toFlowBlocks(nextDoc, { paragraphBlocks: cache });
      const fresh = toFlowBlocks(nextDoc);
      expect(renameBlockIds(incremental)).toEqual(renameBlockIds(fresh));
      // Bounded by O(edit) instead of O(tail): <= 8 clones across 76 blocks.
      expect(clones.mock.calls.length).toBeLessThanOrEqual(8);
    } finally {
      clones.mockRestore();
    }
  });

  test("Enter in a numbered clause updates later clauses in that list while skipping unnumbered paragraphs and tables", () => {
    const cache = new ParagraphBlockCache();
    const doc = buildDoc();
    toFlowBlocks(doc, { paragraphBlocks: cache });

    // Insert a new numbered paragraph right after the first numbered paragraph (index 1).
    const children: PMNode[] = [];
    for (let i = 0; i < doc.childCount; i += 1) {
      children.push(doc.child(i));
      if (i === 1) children.push(makeNumberedPara("Inserted item", 1));
    }
    const nextDoc = schema.node("doc", null, children);

    const clones = spyOn(listMarkerMod, "cloneListCounterState");
    let unnumberedConversions = 0;
    const origKeep = cache.keep.bind(cache);
    const keepSpy = spyOn(cache, "keep").mockImplementation(
      (node, pmStart, listMarker, block) => {
        if (listMarker === null) unnumberedConversions += 1;
        return origKeep(node, pmStart, listMarker, block);
      },
    );
    try {
      const incremental = toFlowBlocks(nextDoc, { paragraphBlocks: cache });
      const fresh = toFlowBlocks(nextDoc);
      expect(renameBlockIds(incremental)).toEqual(renameBlockIds(fresh));
      // 0 unnumbered paragraphs converted after the numbered Enter!
      expect(unnumberedConversions).toBe(0);
      // 10 remaining numbered clauses + 1 inserted = 11 numbered nodes.
      expect(clones.mock.calls.length).toBeLessThanOrEqual(30);
    } finally {
      keepSpy.mockRestore();
      clones.mockRestore();
    }
  });

  test("listMarkerMayTouchCounters false guarantees advanceListMarker neither reads nor mutates counter state", () => {
    const numPrChoices = [
      undefined,
      paragraphNumberingAttr({ kind: "none" }),
      paragraphNumberingAttr({ kind: "levelOnly", ilvl: 0 }),
      paragraphNumberingAttr(
        paragraphNumberingReference({ numId: 1, ilvl: 0 }),
      ),
    ] as const;
    const templateChoices = [
      undefined,
      "",
      "•",
      "1.",
      "%1.",
      "%1.%2.",
    ] as const;
    const markerChoices = [undefined, "", "•", "1.", "%1."] as const;
    const bulletChoices = [undefined, false, true] as const;
    const fmtChoices = [undefined, "decimal", "none", "bullet"] as const;
    const hiddenChoices = [undefined, false, true] as const;

    let checked = 0;
    let falseCases = 0;
    for (const numPr of numPrChoices) {
      for (const numPrFromStyle of [undefined, numPrChoices[3]]) {
        for (const listMarkerTemplate of templateChoices) {
          for (const listMarker of markerChoices) {
            for (const listIsBullet of bulletChoices) {
              for (const listNumFmt of fmtChoices) {
                for (const listMarkerHidden of hiddenChoices) {
                  const attrs: Parameters<
                    typeof listMarkerMod.listMarkerMayTouchCounters
                  >[0] = {};
                  if (numPr !== undefined) attrs.numPr = numPr;
                  if (numPrFromStyle !== undefined) {
                    attrs.numPrFromStyle = numPrFromStyle;
                  }
                  if (listMarkerTemplate !== undefined) {
                    attrs.listMarkerTemplate = listMarkerTemplate;
                  }
                  if (listMarker !== undefined) attrs.listMarker = listMarker;
                  if (listIsBullet !== undefined) {
                    attrs.listIsBullet = listIsBullet;
                  }
                  if (listNumFmt !== undefined) attrs.listNumFmt = listNumFmt;
                  if (listMarkerHidden !== undefined) {
                    attrs.listMarkerHidden = listMarkerHidden;
                  }
                  checked += 1;
                  if (listMarkerMod.listMarkerMayTouchCounters(attrs)) continue;
                  falseCases += 1;
                  let touched = false;
                  const base = listMarkerMod.createListCounterState();
                  base.counters.set(1, [3]);
                  base.lastAdvancedNumId = 1;
                  const recording = new Proxy(base, {
                    get(target, prop, receiver) {
                      touched = true;
                      return Reflect.get(target, prop, receiver);
                    },
                    set(target, prop, value, receiver) {
                      touched = true;
                      return Reflect.set(target, prop, value, receiver);
                    },
                  });
                  listMarkerMod.advanceListMarker(attrs, recording);
                  expect(touched).toBe(false);
                }
              }
            }
          }
        }
      }
    }
    expect(checked).toBeGreaterThan(1000);
    expect(falseCases).toBeGreaterThan(100);
  });

  test("Backspace join reuses tail blocks with bounded list-counter clones and matches fresh conversion", () => {
    const cache = new ParagraphBlockCache();
    const doc = buildDoc();
    toFlowBlocks(doc, { paragraphBlocks: cache });

    // Join paragraphs 4 and 5 (block count -1).
    const children: PMNode[] = [];
    for (let i = 0; i < doc.childCount; i += 1) {
      if (i === 4) {
        children.push(makePara("Joined 4+5"));
      } else if (i === 5) {
        continue;
      } else {
        children.push(doc.child(i));
      }
    }
    const nextDoc = schema.node("doc", null, children);

    const clones = spyOn(listMarkerMod, "cloneListCounterState");
    try {
      const incremental = toFlowBlocks(nextDoc, { paragraphBlocks: cache });
      const fresh = toFlowBlocks(nextDoc);
      expect(renameBlockIds(incremental)).toEqual(renameBlockIds(fresh));
      expect(clones.mock.calls.length).toBeLessThanOrEqual(8);
    } finally {
      clones.mockRestore();
    }
  });
});
