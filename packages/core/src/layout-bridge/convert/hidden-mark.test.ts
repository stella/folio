// SPDX-License-Identifier: MIT
import { expect, test } from "bun:test";

import { schema } from "../../prosemirror/schema";
import { toFlowBlocks } from "./toFlowBlocks";

const hidden = schema.mark("hidden");
function project(
  mark: boolean | undefined,
  inherited: boolean | undefined,
  textHidden: boolean,
) {
  const attrs = {
    ...(inherited === undefined
      ? {}
      : { defaultTextFormatting: { hidden: inherited } }),
    ...(mark === undefined
      ? {}
      : { _originalFormatting: { runProperties: { hidden: mark } } }),
    pageBreakBefore: true,
    spaceBefore: 480,
    spaceAfter: 240,
    styleId: "Normal",
  };
  const doc = schema.node("doc", null, [
    schema.node("paragraph", attrs, [
      schema.text("Marker", textHidden ? [hidden] : []),
    ]),
  ]);
  const p = toFlowBlocks(doc).at(0);
  if (p?.kind !== "paragraph")
    throw new TypeError("Expected a paragraph anchor");
  return p;
}
test("a direct hidden paragraph mark owns the layout collapse", () => {
  const p = project(true, undefined, true);
  expect(p.attrs?.collapsedHiddenMark).toBe(true);
  expect(p.attrs?.suppressEmptyParagraphHeight).toBe(true);
  expect(p.attrs?.pageBreakBefore).toBeUndefined();
  expect(p.attrs?.spacing).toBeUndefined();
  expect(p.attrs?.styleId).toBe("Normal");
  expect(p.runs).toMatchObject([
    { kind: "text", text: "Marker", hidden: true },
  ]);
});
test("a hidden PM paragraph default still works", () => {
  expect(
    project(undefined, true, true).attrs?.suppressEmptyParagraphHeight,
  ).toBe(true);
});
test("visible runs or marks preserve a line", () => {
  expect(
    project(false, true, true).attrs?.suppressEmptyParagraphHeight,
  ).toBeUndefined();
  expect(
    project(undefined, undefined, true).attrs?.suppressEmptyParagraphHeight,
  ).toBeUndefined();
  expect(
    project(true, undefined, false).attrs?.suppressEmptyParagraphHeight,
  ).toBeUndefined();
});
test("hidden inline page breaks do not split visible text", () => {
  for (const hiddenBreak of [false, true]) {
    const br = schema.node("pageBreakRun").mark(hiddenBreak ? [hidden] : []);
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.text("Before"),
        br,
        schema.text("After"),
      ]),
    ]);
    expect(toFlowBlocks(doc).map((b) => b.kind)).toEqual(
      hiddenBreak ? ["paragraph"] : ["paragraph", "pageBreak", "paragraph"],
    );
  }
});

test("a detached watermark retains its host line even when the mark is hidden", () => {
  const doc = schema.node("doc", null, [
    schema.node("paragraph", {
      _detachedWatermarkHost: true,
      _originalFormatting: { runProperties: { hidden: true } },
      spaceAfter: 240,
    }),
  ]);
  const host = toFlowBlocks(doc).at(0);
  if (host?.kind !== "paragraph")
    throw new TypeError("Expected a host paragraph");
  expect(host.attrs?.suppressEmptyParagraphHeight).toBe(false);
  expect(host.attrs?.collapsedHiddenMark).toBeUndefined();
  expect(host.attrs?.keepNext).not.toBe(true);
  expect(host.attrs?.spacing?.after).toBe(16);
});
