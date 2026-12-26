/**
 * Text typed over words of the author's own pending insertion edits that
 * insertion in place: the struck words go outright and the typed text joins
 * the insertion, which stays one record with its id and stamp, inside the
 * links and content controls within it that hold the whole range. A range
 * that reaches past the insertion, an insertion of another author, or a
 * record nested in the insertion keeps the tracked replacement.
 */
import { describe, expect, test } from "bun:test";

import { propertyTestTimeout } from "../../../../../test/property-testing";
import type { Document, ParagraphContent, Run } from "../../model/document";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import { allocateEditorIntentIds, compileEditorIntent } from "../editorIntent";
import { paragraphLength } from "../offsets";
import {
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
} from "../types";

const PARA_ID = "12345678";
const AUTHOR = "Author";
const INSERTED_AT = "2026-01-05T10:00:00Z";
const TYPED_AT = "2026-02-01T00:00:00Z";
const BEFORE = "Clause: ";
const INSERTED = "the Buyer may terminate the agreement ";
const AFTER = "on notice.";

const run = (text: string, bold?: true): Run => ({
  type: "run",
  ...(bold === undefined ? {} : { formatting: { bold } }),
  content: [{ type: "text", text }],
});

const paragraphOf = (content: ParagraphContent[]): Document => ({
  package: {
    document: { content: [{ type: "paragraph", paraId: PARA_ID, content }] },
  },
});

const insertion = (
  info: { id: number; author: string; suggestionId?: string },
  content: ParagraphContent[],
): ParagraphContent => ({
  type: "insertion",
  info: { ...info, date: INSERTED_AT },
  content,
});

const documentOf = (author: string): Document =>
  paragraphOf([
    run(BEFORE),
    insertion({ id: 5, author }, [run(INSERTED, true)]),
    run(AFTER),
  ]);

const contentOf = (document: Document): ParagraphContent[] => {
  const [block] = document.package.document.content;
  if (block?.type !== "paragraph") throw new TypeError("No paragraph.");
  return block.content;
};

/** Every tracked record of a value, outermost first. */
const recordsOf = (
  value: unknown,
  out: { type: string; id: unknown; date: unknown }[] = [],
) => {
  if (Array.isArray(value)) for (const item of value) recordsOf(item, out);
  else if (typeof value === "object" && value !== null) {
    const info: unknown = Reflect.get(value, "info");
    if (typeof info === "object" && info !== null)
      out.push({
        type: String(Reflect.get(value, "type")),
        id: Reflect.get(info, "id"),
        date: Reflect.get(info, "date"),
      });
    for (const field of Object.values(value)) recordsOf(field, out);
  }
  return out;
};

const textOf = (value: unknown): string => {
  if (Array.isArray(value)) return value.map(textOf).join("");
  if (typeof value !== "object" || value === null) return "";
  if (Reflect.get(value, "type") === "text")
    return String(Reflect.get(value, "text"));
  return Object.values(value).map(textOf).join("");
};

const resolvedDocument = (
  document: Document,
  decision: RevisionDecision,
): Document => {
  const ids = recordsOf(contentOf(document)).flatMap(({ id }) =>
    typeof id === "number" ? [id] : [],
  );
  const resolved = applyDocumentOp(document, {
    type: "resolveRevision",
    story: OP_STORIES.MAIN,
    revisionIds: ids,
    decision,
  });
  if (resolved.isErr()) throw resolved.error;
  return resolved.value.document;
};

const resolveAll = (document: Document, decision: RevisionDecision) =>
  contentOf(resolvedDocument(document, decision));

/** A value's text with its comment and bookmark markers spelled out. */
const markedText = (value: unknown): string => {
  if (Array.isArray(value)) return value.map(markedText).join("");
  if (typeof value !== "object" || value === null) return "";
  const id = String(Reflect.get(value, "id"));
  switch (Reflect.get(value, "type")) {
    case "text":
      return String(Reflect.get(value, "text"));
    case "commentRangeStart":
      return `[${id}`;
    case "commentRangeEnd":
      return `]${id}`;
    case "commentReference":
      return `^${id}`;
    case "bookmarkStart":
      return `{${id}`;
    case "bookmarkEnd":
      return `}${id}`;
    default:
      return Object.values(value).map(markedText).join("");
  }
};

/** The text of every node of `type` in a value, each node's text in turn. */
const textsWithin = (value: unknown, type: string): string[] => {
  if (Array.isArray(value))
    return value.flatMap((item) => textsWithin(item, type));
  if (typeof value !== "object" || value === null) return [];
  if (Reflect.get(value, "type") === type) return [textOf(value)];
  return Object.values(value).flatMap((field) => textsWithin(field, type));
};

/** The ids of the tracked records holding the text leaf `text`, outermost first. */
const recordIdsHolding = (
  value: unknown,
  text: string,
): unknown[] | undefined => {
  if (Array.isArray(value)) {
    for (const item of value) {
      const found = recordIdsHolding(item, text);
      if (found !== undefined) return found;
    }
    return undefined;
  }
  if (typeof value !== "object" || value === null) return undefined;
  if (Reflect.get(value, "type") === "text")
    return Reflect.get(value, "text") === text ? [] : undefined;
  for (const field of Object.values(value)) {
    const found = recordIdsHolding(field, text);
    if (found === undefined) continue;
    const info: unknown = Reflect.get(value, "info");
    return typeof info === "object" && info !== null
      ? [Reflect.get(info, "id"), ...found]
      : found;
  }
  return undefined;
};

const replace = ({
  document,
  from,
  to,
  text,
  author = AUTHOR,
}: {
  document: Document;
  from: number;
  to: number;
  text: string;
  author?: string;
}): Document => {
  const at = (offset: number) => ({
    story: OP_STORIES.MAIN,
    blockId: PARA_ID,
    offset,
  });
  const intent = {
    type: "replaceText",
    from: at(from),
    to: at(to),
    text,
  } as const;
  const ids = allocateEditorIntentIds(document, intent).unwrap();
  const compiled = compileEditorIntent(document, {
    intent,
    mode: {
      type: "suggesting",
      revision: { id: ids.revisionId, author, date: TYPED_AT },
      newIds: ids.newIds,
    },
  });
  if (compiled.isErr()) throw compiled.error;
  const applied = applyDocumentOps(document, compiled.value.ops);
  if (applied.isErr()) throw applied.error;
  return applied.value.document;
};

const START = BEFORE.length;
const END = START + INSERTED.length;

describe("typing over one's own pending insertion", () => {
  test(
    "every range inside it keeps one insertion with its id and stamp",
    () => {
      let edits = 0;
      for (const text of ["", "rescind"])
        for (let from = START; from < END; from += 1)
          for (let to = from + 1; to <= END; to += 1) {
            const label = JSON.stringify({ from, to, text });
            const edited = replace({
              document: documentOf(AUTHOR),
              from,
              to,
              text,
            });
            const kept = `${INSERTED.slice(0, from - START)}${text}${INSERTED.slice(to - START)}`;
            // One bold run in one insertion: the typed text takes the
            // insertion's formatting and joins its runs.
            const held =
              kept === ""
                ? []
                : [insertion({ id: 5, author: AUTHOR }, [run(kept, true)])];
            expect([label, contentOf(edited)]).toEqual([
              label,
              [run(BEFORE), ...held, run(AFTER)],
            ]);
            expect([
              label,
              textOf(resolveAll(edited, REVISION_DECISIONS.ACCEPT)),
            ]).toEqual([label, `${BEFORE}${kept}${AFTER}`]);
            expect([
              label,
              textOf(resolveAll(edited, REVISION_DECISIONS.REJECT)),
            ]).toEqual([label, `${BEFORE}${AFTER}`]);
            edits += 1;
          }
      expect(edits).toBe(INSERTED.length * (INSERTED.length + 1));
    },
    propertyTestTimeout(30_000),
  );

  test("a range reaching past the insertion keeps the tracked replacement", () => {
    const edited = replace({
      document: documentOf(AUTHOR),
      from: START - 2,
      to: START + 3,
      text: "X",
    });
    expect(
      recordsOf(contentOf(edited)).filter(
        ({ type, id }) => type === "insertion" && id !== 5,
      ),
    ).toHaveLength(1);
    expect(textOf(resolveAll(edited, REVISION_DECISIONS.ACCEPT))).toBe(
      `ClauseX Buyer may terminate the agreement ${AFTER}`,
    );
    expect(textOf(resolveAll(edited, REVISION_DECISIONS.REJECT))).toBe(
      `${BEFORE}${AFTER}`,
    );
  });

  test("another author's insertion keeps the tracked replacement", () => {
    const edited = replace({
      document: documentOf("Other"),
      from: START + 14,
      to: START + 23,
      text: "rescind",
    });
    expect(
      recordsOf(contentOf(edited)).filter(({ id }) => id !== 5),
    ).not.toHaveLength(0);
    expect(textOf(resolveAll(edited, REVISION_DECISIONS.ACCEPT))).toBe(
      `${BEFORE}the Buyer may rescind the agreement ${AFTER}`,
    );
    expect(textOf(resolveAll(edited, REVISION_DECISIONS.REJECT))).toBe(
      `${BEFORE}${AFTER}`,
    );
  });
});

describe("containers and records inside one's own insertion", () => {
  const LINK = {
    type: "hyperlink",
    rId: "rId1",
    href: "https://example.invalid/",
  } as const;
  // "See " | link "example" | "."
  const linked = () =>
    paragraphOf([
      run("See "),
      insertion({ id: 5, author: AUTHOR }, [
        { ...LINK, children: [run("example")] },
      ]),
      run("."),
    ]);
  test.each([
    [4, 11, "site", "site"],
    [4, 8, "site", "siteple"],
    [6, 9, "X", "exXle"],
    [9, 11, "s", "examps"],
  ])(
    "replacing %i to %i of a link with %p keeps the text in the link",
    (from, to, text, linkText) => {
      const edited = replace({ document: linked(), from, to, text });
      // Edited in place: one record, the link inside it.
      expect(recordsOf(contentOf(edited)).map(({ id }) => id)).toEqual([5]);
      expect(textsWithin(contentOf(edited), "hyperlink")).toEqual([linkText]);
      const accepted = resolveAll(edited, REVISION_DECISIONS.ACCEPT);
      expect(textsWithin(accepted, "hyperlink")).toEqual([linkText]);
      expect(textOf(accepted)).toBe(`See ${linkText}.`);
      expect(textOf(resolveAll(edited, REVISION_DECISIONS.REJECT))).toBe(
        "See .",
      );
    },
  );

  test("a range past the link's end leaves the text outside the link", () => {
    // "See " | link "example" + " now" | "."
    const document = paragraphOf([
      run("See "),
      insertion({ id: 5, author: AUTHOR }, [
        { ...LINK, children: [run("example")] },
        run(" now"),
      ]),
      run("."),
    ]);
    const edited = replace({ document, from: 9, to: 13, text: "Z" });
    expect(recordsOf(contentOf(edited)).map(({ id }) => id)).toEqual([5]);
    const accepted = resolveAll(edited, REVISION_DECISIONS.ACCEPT);
    expect(textsWithin(accepted, "hyperlink")).toEqual(["examp"]);
    expect(textOf(accepted)).toBe("See exampZow.");
    expect(textOf(resolveAll(edited, REVISION_DECISIONS.REJECT))).toBe("See .");
  });

  // "A " | control "term" | "."
  const controlled = () =>
    paragraphOf([
      run("A "),
      insertion({ id: 5, author: AUTHOR }, [
        {
          type: "inlineSdt",
          properties: { sdtType: "richText", id: 7 },
          content: [run("term")],
        },
      ]),
      run("."),
    ]);
  test.each([
    [3, 5, "XX", "tXXm"],
    [2, 6, "clause", "clause"],
    [2, 3, "F", "Ferm"],
    [5, 6, "s", "ters"],
  ])(
    "replacing %i to %i of a content control with %p keeps the text in the control",
    (from, to, text, controlText) => {
      const edited = replace({ document: controlled(), from, to, text });
      // Edited in place: one record, the control inside it.
      expect(recordsOf(contentOf(edited)).map(({ id }) => id)).toEqual([5]);
      expect(textsWithin(contentOf(edited), "inlineSdt")).toEqual([
        controlText,
      ]);
      const accepted = resolveAll(edited, REVISION_DECISIONS.ACCEPT);
      expect(textsWithin(accepted, "inlineSdt")).toEqual([controlText]);
      expect(textOf(accepted)).toBe(`A ${controlText}.`);
      expect(textOf(resolveAll(edited, REVISION_DECISIONS.REJECT))).toBe("A .");
    },
  );

  test.each([
    ["another author", { author: "Other" }],
    ["a suggestion", { author: AUTHOR, suggestionId: "suggestion-1" }],
  ])(
    "a record of %s nested in the insertion keeps the tracked replacement",
    (_, nested) => {
      // "Text " | own "alpha " with nested "beta" | "."
      const document = paragraphOf([
        run("Text "),
        insertion({ id: 5, author: AUTHOR }, [
          run("alpha "),
          insertion({ id: 9, ...nested }, [run("beta")]),
        ]),
        run("."),
      ]);
      const edited = replace({ document, from: 5, to: 15, text: "gamma" });
      const holders = recordIdsHolding(contentOf(edited), "gamma");
      expect(holders).toBeDefined();
      expect(holders).not.toContain(5);
      expect(textOf(resolveAll(edited, REVISION_DECISIONS.ACCEPT))).toBe(
        "Text gamma.",
      );
      expect(textOf(resolveAll(edited, REVISION_DECISIONS.REJECT))).toBe(
        "Text .",
      );
    },
  );
});

describe("leaves of one's own insertion other than its plain text", () => {
  const fieldChar = (charType: "begin" | "separate" | "end"): Run => ({
    type: "run",
    content: [{ type: "fieldChar", charType }],
  });

  test("a simple field holding another record keeps the tracked replacement", () => {
    // "See " | own "Page " + field with another author's "3" | "."
    const document = paragraphOf([
      run("See "),
      insertion({ id: 5, author: AUTHOR }, [
        run("Page "),
        {
          type: "simpleField",
          instruction: "PAGE",
          fieldType: "PAGE",
          content: [insertion({ id: 9, author: "Other" }, [run("3")])],
        },
      ]),
      run("."),
    ]);
    const [paragraph] = document.package.document.content;
    if (paragraph?.type !== "paragraph") throw new TypeError("No paragraph.");
    const edited = replace({
      document,
      from: 4,
      to: paragraphLength(paragraph) - 1,
      text: "Section 2",
    });
    const holders = recordIdsHolding(contentOf(edited), "Section 2");
    expect(holders).toBeDefined();
    expect(holders).not.toContain(5);
    expect(textOf(resolveAll(edited, REVISION_DECISIONS.ACCEPT))).toBe(
      "See Section 2.",
    );
    expect(textOf(resolveAll(edited, REVISION_DECISIONS.REJECT))).toBe("See .");
  });

  test("a complex field's characters keep the tracked replacement", () => {
    // own "See " + field "REF" with another author's result "1.1" | "."
    const document = paragraphOf([
      insertion({ id: 5, author: AUTHOR }, [
        run("See "),
        fieldChar("begin"),
        { type: "run", content: [{ type: "instrText", text: " REF sec " }] },
        fieldChar("separate"),
        insertion({ id: 9, author: "Other" }, [run("1.1")]),
        fieldChar("end"),
      ]),
      run("."),
    ]);
    const edited = replace({ document, from: 0, to: 7, text: "Clause " });
    const holders = recordIdsHolding(contentOf(edited), "Clause ");
    expect(holders).toBeDefined();
    expect(holders).not.toContain(5);
    expect(textOf(resolveAll(edited, REVISION_DECISIONS.REJECT))).toBe(".");
  });

  test.each([
    [2, 4, [{ type: "tab" }, { type: "text", text: "hello" }], "A Xello."],
    [6, 8, [{ type: "text", text: "hello" }, { type: "tab" }], "A hellX."],
  ] as const)(
    "a range from %i to %i with a tab at its edge edits the insertion in place",
    (from, to, content, acceptedText) => {
      const document = paragraphOf([
        run("A "),
        insertion({ id: 5, author: AUTHOR }, [
          { type: "run", content: [...content] },
        ]),
        run("."),
      ]);
      const edited = replace({ document, from, to, text: "X" });
      expect(recordsOf(contentOf(edited)).map(({ id }) => id)).toEqual([5]);
      expect(textOf(resolveAll(edited, REVISION_DECISIONS.ACCEPT))).toBe(
        acceptedText,
      );
      expect(textOf(resolveAll(edited, REVISION_DECISIONS.REJECT))).toBe("A .");
    },
  );
});

describe("markers at the edges of words typed over in one's own insertion", () => {
  // A comment (1) or a bookmark (2) around, ending with, or starting with
  // the words "alpha" inside the insertion.
  const MARKERS = {
    comment: {
      start: { type: "commentRangeStart", id: 1 },
      end: [
        { type: "commentRangeEnd", id: 1 },
        { type: "commentReference", id: 1 },
      ],
    },
    bookmark: {
      start: { type: "bookmarkStart", id: 2, name: "mark2" },
      end: [{ type: "bookmarkEnd", id: 2 }],
    },
  } as const satisfies Record<
    string,
    { start: ParagraphContent; end: readonly ParagraphContent[] }
  >;
  const SHAPES = {
    "around the words": {
      words: 4,
      inserted: (start: ParagraphContent, end: readonly ParagraphContent[]) => [
        start,
        run("alpha"),
        ...end,
        run(" gamma"),
      ],
    },
    "ending with the words": {
      words: 8,
      inserted: (start: ParagraphContent, end: readonly ParagraphContent[]) => [
        start,
        run("one "),
        run("alpha"),
        ...end,
        run(" gamma"),
      ],
    },
    "starting with the words": {
      words: 4,
      inserted: (start: ParagraphContent, end: readonly ParagraphContent[]) => [
        start,
        run("alpha"),
        run(" gamma"),
        ...end,
      ],
    },
  } as const;

  /** The accepted text, markers spelled out, and the comments that stay. */
  const accepted = (document: Document) => {
    const resolved = resolvedDocument(document, REVISION_DECISIONS.ACCEPT);
    return {
      text: markedText(contentOf(resolved)),
      comments: (resolved.package.document.comments ?? []).map(({ id }) => id),
    };
  };

  for (const [kind, { start, end }] of Object.entries(MARKERS))
    for (const [shape, { words, inserted }] of Object.entries(SHAPES))
      test(`a ${kind} ${shape} ends as the tracked replacement does once accepted`, () => {
        const document: Document = {
          package: {
            document: {
              content: [
                {
                  type: "paragraph",
                  paraId: PARA_ID,
                  content: [
                    run("See "),
                    insertion({ id: 5, author: AUTHOR }, inserted(start, end)),
                    run("."),
                  ],
                },
              ],
              comments: [{ id: 1, author: "Owner", content: [] }],
            },
          },
        };
        const range = { document, from: words, to: words + 5, text: "beta" };
        const inPlace = replace(range);
        expect(recordsOf(contentOf(inPlace)).map(({ id }) => id)).toEqual([5]);
        const tracked = replace({ ...range, author: "Other" });
        expect(accepted(inPlace)).toEqual(accepted(tracked));
      });

  // A range opening before the words that keeps nothing else retires with
  // them (`rangeEndAfterDeletion`); a reference between is no content.
  test("a comment opening before the words, past another comment's reference, ends as the tracked replacement does once accepted", () => {
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              paraId: PARA_ID,
              content: [
                run("See "),
                { type: "commentRangeStart", id: 1 },
                { type: "commentReference", id: 2 },
                insertion({ id: 5, author: AUTHOR }, [run("alpha")]),
                { type: "commentRangeEnd", id: 1 },
                { type: "commentReference", id: 1 },
                run("."),
              ],
            },
          ],
          comments: [
            { id: 1, author: "Owner", content: [] },
            { id: 2, author: "Owner", content: [] },
          ],
        },
      },
    };
    const range = { document, from: 5, to: 10, text: "beta" };
    const own = replace(range);
    const tracked = replace({ ...range, author: "Other" });
    expect(accepted(own)).toEqual(accepted(tracked));
  });

  // The words begin past the markers at their start, as the deletion's
  // unstated gap does.
  test("a comment opening at the start of the paragraph, just before the words, ends as the tracked replacement does once accepted", () => {
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              paraId: PARA_ID,
              content: [
                { type: "commentRangeStart", id: 1 },
                insertion({ id: 5, author: AUTHOR }, [run("alpha")]),
                { type: "commentRangeEnd", id: 1 },
                { type: "commentReference", id: 1 },
                run("."),
              ],
            },
          ],
          comments: [{ id: 1, author: "Owner", content: [] }],
        },
      },
    };
    const range = { document, from: 0, to: 5, text: "beta" };
    const own = replace(range);
    const tracked = replace({ ...range, author: "Other" });
    expect(accepted(own)).toEqual(accepted(tracked));
  });
});
