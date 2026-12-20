import { expect, test } from "bun:test";

import { schema } from "../prosemirror/schema";
import { openingPrefix } from "./openingPreview";

const paragraph = (text: string, attrs: Record<string, unknown> = {}) =>
  schema.node("paragraph", attrs, [schema.text(text)]);
const boundary = paragraph("private suffix", { pageBreakBefore: true });
test("an opening ends at the first forced boundary and excludes later text", () => {
  for (const length of [1, 2, 17, 127]) {
    const prefix = Array.from({ length }, (_, i) => paragraph(String(i)));
    const full = schema.node("doc", null, [...prefix, boundary, boundary]);
    const clipped = openingPrefix(full);
    expect(clipped?.eq(schema.node("doc", null, prefix))).toBe(true);
    expect(full.childCount).toBe(length + 2);
  }
});
test("dependent, unbounded and unsupported prefixes defer to full layout", () => {
  const text = paragraph("a");
  for (const children of [
    [text, text],
    [paragraph("a", { keepNext: true }), boundary],
    [paragraph("a", { _sectionProperties: {} }), boundary],
    [paragraph("a", { numPr: { numId: 1 } }), boundary],
    [paragraph("x".repeat(16385)), boundary],
    [...Array.from({ length: 128 }, () => text), boundary],
    [
      schema.node("paragraph", null, [schema.text("x", [schema.mark("bold")])]),
      boundary,
    ],
  ])
    expect(openingPrefix(schema.node("doc", null, children))).toBeNull();
});
