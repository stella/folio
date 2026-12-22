import { describe, expect, test } from "bun:test";
import { Schema } from "prosemirror-model";

import { findParagraphByParaId } from "../prosemirror/utils/findParagraphByParaId";
import {
  clampRangeToDocSize,
  resolveFolioAIBlockRange,
  resolveFolioAITextRange,
  resolvePassageRange,
} from "./blockRange";
import {
  createFolioAIEditSnapshot,
  createFolioAITextRangeHandle,
} from "./snapshot";

const schema = new Schema({
  nodes: {
    doc: { content: "block+" },
    paragraph: {
      group: "block",
      content: "inline*",
      attrs: { paraId: { default: null } },
    },
    pageBreakRun: { group: "inline", inline: true, atom: true },
    text: { group: "inline" },
  },
});

const makeDoc = (blocks: { paraId: string | null; text: string }[]) =>
  schema.node(
    "doc",
    null,
    blocks.map((block) =>
      schema.node("paragraph", { paraId: block.paraId }, [
        schema.text(block.text),
      ]),
    ),
  );

describe("clampRangeToDocSize", () => {
  test("passes a range untouched when both endpoints sit inside the doc", () => {
    expect(clampRangeToDocSize(100, { from: 12, to: 34 })).toEqual({
      from: 12,
      to: 34,
    });
  });

  test("clamps `to` when it points one past the doc end", () => {
    expect(clampRangeToDocSize(100, { from: 50, to: 101 })).toEqual({
      from: 50,
      to: 100,
    });
  });

  test("clamps both endpoints when both exceed the doc", () => {
    expect(clampRangeToDocSize(50, { from: 80, to: 120 })).toEqual({
      from: 50,
      to: 50,
    });
  });

  test("clamps a negative `from` up to zero", () => {
    expect(clampRangeToDocSize(100, { from: -5, to: 20 })).toEqual({
      from: 0,
      to: 20,
    });
  });

  test("preserves a cursor range (from === to)", () => {
    expect(clampRangeToDocSize(100, { from: 42, to: 42 })).toEqual({
      from: 42,
      to: 42,
    });
  });

  test("yields a doc-end cursor when both endpoints are well past the end", () => {
    // `TextSelection.between` falls back to a cursor selection when both
    // endpoints collapse — that is the intended behavior for stale ids.
    expect(clampRangeToDocSize(20, { from: 1000, to: 1500 })).toEqual({
      from: 20,
      to: 20,
    });
  });
});

describe("resolveFolioAIBlockRange", () => {
  test("a recorded lowercase id resolves in the live document", () => {
    const doc = makeDoc([{ paraId: "12ABCDEF", text: "Live" }]);
    expect(findParagraphByParaId(doc, "12abcdef")?.node).toBe(doc.firstChild);
  });
  test("a recorded lowercase id resolves against a canonical snapshot key", () => {
    const snapshot = createFolioAIEditSnapshot(
      makeDoc([{ paraId: "12ABCDEF", text: "Live" }]),
    );
    const doc = makeDoc([{ paraId: null, text: "Live" }]);
    expect(
      resolveFolioAIBlockRange({ doc, snapshot, blockId: "12abcdef" }),
    ).toEqual({ from: 0, to: 6 });
  });
  test("resolves paraId block ids against the live document before snapshot positions", () => {
    const snapshot = createFolioAIEditSnapshot(
      makeDoc([
        { paraId: "11111111", text: "Before" },
        { paraId: "AAAA0001", text: "Target" },
      ]),
    );
    const liveDoc = makeDoc([
      { paraId: "22222222", text: "Inserted" },
      { paraId: "11111111", text: "Before" },
      { paraId: "AAAA0001", text: "Target" },
    ]);

    const range = resolveFolioAIBlockRange({
      blockId: "AAAA0001",
      doc: liveDoc,
      snapshot,
    });

    if (range === null) {
      throw new Error("Expected paraId-backed block to resolve");
    }
    expect(liveDoc.resolve(range.from + 1).parent.textContent).toBe("Target");
  });

  test("keeps seq fallback block ids anchored to the snapshot", () => {
    const snapshot = createFolioAIEditSnapshot(
      makeDoc([
        { paraId: null, text: "Before" },
        { paraId: null, text: "Target" },
      ]),
    );
    const liveDoc = makeDoc([
      { paraId: null, text: "Inserted" },
      { paraId: null, text: "Before" },
      { paraId: null, text: "Target" },
    ]);

    const range = resolveFolioAIBlockRange({
      blockId: "seq-0002",
      doc: liveDoc,
      snapshot,
    });

    if (range === null) {
      throw new Error("Expected seq-backed block to resolve");
    }
    expect(liveDoc.resolve(range.from + 1).parent.textContent).toBe("Inserted");
  });

  test("resolves a seq fallback id positionally when the live doc allocated hex paraIds", () => {
    // The docx-justification scroll path passes no snapshot, so the
    // resolver builds one from the live doc. By then `ParaIdAllocator`
    // has minted a fresh hex paraId for every paragraph the source DOCX
    // left without a `w14:paraId`, so the live-doc snapshot keys those
    // blocks by hex and never reproduces the server's `seq-NNNN`: the
    // direct anchor lookup misses and no node carries a `seq-` paraId.
    // The seq number is the block's 1-based document position, so it
    // must still resolve there.
    const liveDoc = makeDoc([
      { paraId: "0A0A0A0A", text: "Title" },
      { paraId: "0B0B0B0B", text: "Before" },
      { paraId: "0C0C0C0C", text: "Target" },
    ]);

    const range = resolveFolioAIBlockRange({
      blockId: "seq-0003",
      doc: liveDoc,
    });

    if (range === null) {
      throw new Error("Expected seq fallback to resolve positionally");
    }
    expect(liveDoc.resolve(range.from + 1).parent.textContent).toBe("Target");
  });

  test("returns null for a seq id past the end of the document", () => {
    const liveDoc = makeDoc([{ paraId: "0A0A0A0A", text: "Only" }]);

    expect(
      resolveFolioAIBlockRange({ blockId: "seq-0009", doc: liveDoc }),
    ).toBeNull();
  });

  test("returns null instead of resolving Object.prototype for a __proto__ block id", () => {
    // A plain `anchors[blockId]` lookup resolves "__proto__" to
    // Object.prototype instead of undefined, which then has no `from`/`to`
    // and yields NaN positions further down. An untrusted blockId (e.g.
    // from an agent tool call) must fail cleanly instead.
    const liveDoc = makeDoc([{ paraId: "0A0A0A0A", text: "Only" }]);

    expect(
      resolveFolioAIBlockRange({ blockId: "__proto__", doc: liveDoc }),
    ).toBeNull();
  });
});

describe("resolveFolioAITextRange", () => {
  test("maps clean-text offsets and rejects a stale selection hash", () => {
    const doc = makeDoc([{ paraId: "AAAA0001", text: "Payment is due" }]);
    const snapshot = createFolioAIEditSnapshot(doc);
    const range = createFolioAITextRangeHandle({
      blockId: "AAAA0001",
      text: "Payment is due",
      startOffset: 8,
      endOffset: 10,
    });
    if (range === null) {
      throw new Error("Expected a text range handle");
    }

    const resolved = resolveFolioAITextRange({ range, doc, snapshot });
    expect(resolved).not.toBeNull();
    expect(
      resolveFolioAITextRange({
        range: { ...range, selectedTextHash: "hstale" },
        doc,
        snapshot,
      }),
    ).toBeNull();
  });

  test("maps either adjacent text range around an inline page-break carrier", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", { paraId: "AAAA0001" }, [
        schema.text("A"),
        schema.node("pageBreakRun"),
        schema.text("B"),
      ]),
    ]);
    const snapshot = createFolioAIEditSnapshot(doc);
    const left = createFolioAITextRangeHandle({
      blockId: "AAAA0001",
      text: "AB",
      startOffset: 0,
      endOffset: 1,
    });
    const right = createFolioAITextRangeHandle({
      blockId: "AAAA0001",
      text: "AB",
      startOffset: 1,
      endOffset: 2,
    });
    if (left === null || right === null) {
      throw new Error("Expected text range handles");
    }

    expect(resolveFolioAITextRange({ range: left, doc, snapshot })).toEqual({
      from: 1,
      to: 2,
    });
    expect(resolveFolioAITextRange({ range: right, doc, snapshot })).toEqual({
      from: 3,
      to: 4,
    });
  });

  test("refuses a generic text range that crosses an inline page-break carrier", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", { paraId: "AAAA0001" }, [
        schema.text("A"),
        schema.node("pageBreakRun"),
        schema.text("B"),
      ]),
    ]);
    const snapshot = createFolioAIEditSnapshot(doc);
    const range = createFolioAITextRangeHandle({
      blockId: "AAAA0001",
      text: "AB",
      startOffset: 0,
      endOffset: 2,
    });
    if (range === null) {
      throw new Error("Expected text range handle");
    }

    expect(resolveFolioAITextRange({ range, doc, snapshot })).toBeNull();
  });
});

// Schema with an inline mark so passage matches can span multiple styled runs
// (adjacent text nodes with different marks), mirroring how a real DOCX block
// splits a sentence across runs.
const richSchema = new Schema({
  nodes: {
    doc: { content: "block+" },
    paragraph: {
      group: "block",
      content: "inline*",
      attrs: { paraId: { default: null } },
    },
    pageBreakRun: { group: "inline", inline: true, atom: true },
    text: { group: "inline" },
  },
  marks: {
    strong: {},
  },
});

type Run = { text: string; strong?: boolean };

const makeRichDoc = (blocks: { paraId: string | null; runs: Run[] }[]) =>
  richSchema.node(
    "doc",
    null,
    blocks.map((block) =>
      richSchema.node(
        "paragraph",
        { paraId: block.paraId },
        block.runs.map((run) =>
          richSchema.text(
            run.text,
            run.strong === true ? [richSchema.mark("strong")] : null,
          ),
        ),
      ),
    ),
  );

describe("resolvePassageRange", () => {
  test("maps an exact text match to the covering PM range", () => {
    const doc = makeRichDoc([
      { paraId: "AAAA0001", runs: [{ text: "Payment is due on receipt" }] },
    ]);

    const range = resolvePassageRange({
      blockId: "AAAA0001",
      text: "is due",
      doc,
    });

    if (range === null) {
      throw new Error("Expected an exact match to resolve");
    }
    expect(doc.textBetween(range.from, range.to)).toBe("is due");
  });

  test("keeps an adjacent passage on its side of an inline page-break carrier", () => {
    const doc = richSchema.node("doc", null, [
      richSchema.node("paragraph", { paraId: "AAAA0001" }, [
        richSchema.text("left"),
        richSchema.node("pageBreakRun"),
        richSchema.text("right"),
      ]),
    ]);

    expect(
      resolvePassageRange({ blockId: "AAAA0001", text: "left", doc }),
    ).toEqual({
      from: 1,
      to: 5,
    });
    expect(
      resolvePassageRange({ blockId: "AAAA0001", text: "right", doc }),
    ).toEqual({
      from: 6,
      to: 11,
    });
    expect(
      resolvePassageRange({ blockId: "AAAA0001", text: "leftright", doc }),
    ).toBeNull();
  });

  test("matches across collapsed / extra whitespace between needle and document", () => {
    const doc = makeRichDoc([
      { paraId: "AAAA0001", runs: [{ text: "Payment  is   due\ton receipt" }] },
    ]);

    const range = resolvePassageRange({
      blockId: "AAAA0001",
      text: "Payment is due on receipt",
      doc,
    });

    if (range === null) {
      throw new Error("Expected a whitespace-normalized match to resolve");
    }
    expect(doc.textBetween(range.from, range.to)).toBe(
      "Payment  is   due\ton receipt",
    );
  });

  test("ignores leading and trailing whitespace on the needle", () => {
    const doc = makeRichDoc([
      { paraId: "AAAA0001", runs: [{ text: "Payment is due on receipt" }] },
    ]);

    const range = resolvePassageRange({
      blockId: "AAAA0001",
      text: "  is due\n",
      doc,
    });

    if (range === null) {
      throw new Error("Expected a trimmed needle to resolve");
    }
    expect(doc.textBetween(range.from, range.to)).toBe("is due");
  });

  test("falls back to a case-insensitive match when the exact case is absent", () => {
    const doc = makeRichDoc([
      { paraId: "AAAA0001", runs: [{ text: "Payment is due" }] },
    ]);

    const range = resolvePassageRange({
      blockId: "AAAA0001",
      text: "PAYMENT IS DUE",
      doc,
    });

    if (range === null) {
      throw new Error("Expected a case-insensitive fallback to resolve");
    }
    expect(doc.textBetween(range.from, range.to)).toBe("Payment is due");
  });

  test("prefers a case-sensitive match over an earlier case-insensitive one", () => {
    const doc = makeRichDoc([
      { paraId: "AAAA0001", runs: [{ text: "note NOTE note" }] },
    ]);

    const range = resolvePassageRange({
      blockId: "AAAA0001",
      text: "NOTE",
      doc,
    });

    if (range === null) {
      throw new Error("Expected a case-sensitive match to resolve");
    }
    // The exact-case pass finds the middle occurrence, not the first (lowercase) one.
    expect(range.from).toBe(
      doc.textBetween(0, doc.content.size).indexOf("NOTE") + 1,
    );
    expect(doc.textBetween(range.from, range.to)).toBe("NOTE");
  });

  test("resolves a match that spans two styled runs", () => {
    const doc = makeRichDoc([
      {
        paraId: "AAAA0001",
        runs: [{ text: "Payment " }, { text: "is due", strong: true }],
      },
    ]);

    const range = resolvePassageRange({
      blockId: "AAAA0001",
      text: "Payment is due",
      doc,
    });

    if (range === null) {
      throw new Error("Expected a match spanning styled runs to resolve");
    }
    expect(doc.textBetween(range.from, range.to)).toBe("Payment is due");
  });

  test("treats regex metacharacters in the needle as literal text", () => {
    const doc = makeRichDoc([
      { paraId: "AAAA0001", runs: [{ text: "Total: $1,000 (net) due" }] },
    ]);

    const range = resolvePassageRange({
      blockId: "AAAA0001",
      text: "$1,000 (net)",
      doc,
    });

    if (range === null) {
      throw new Error("Expected a literal match for regex-special text");
    }
    expect(doc.textBetween(range.from, range.to)).toBe("$1,000 (net)");
  });

  test("returns null when the text does not occur in the block", () => {
    const doc = makeRichDoc([
      { paraId: "AAAA0001", runs: [{ text: "Payment is due" }] },
    ]);

    expect(
      resolvePassageRange({ blockId: "AAAA0001", text: "termination", doc }),
    ).toBeNull();
  });

  test("returns null for an unknown block id", () => {
    const doc = makeRichDoc([
      { paraId: "AAAA0001", runs: [{ text: "Payment is due" }] },
    ]);

    expect(
      resolvePassageRange({ blockId: "ZZZZ9999", text: "Payment", doc }),
    ).toBeNull();
  });

  test("returns null for whitespace-only needle text", () => {
    const doc = makeRichDoc([
      { paraId: "AAAA0001", runs: [{ text: "Payment is due" }] },
    ]);

    expect(
      resolvePassageRange({ blockId: "AAAA0001", text: "   ", doc }),
    ).toBeNull();
  });
});
