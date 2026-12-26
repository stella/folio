import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";
import { EditorState, type Plugin } from "prosemirror-state";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../../../test/property-testing";
import { requireNodeType } from "../../../../../../test/schemaTypes";
import { MAX_REVIEW_HISTORY_ATTRIBUTE_LENGTH } from "../../../reviewHistoryLimits";
import { schema } from "../../schema";
import { validateProseMirrorDocument } from "../../validation";
import {
  bookmarkBoundaryDomAttributes,
  parseBookmarkBoundaryDom,
} from "./bookmarkBoundaryDom";
import { BookmarkBoundaryExtension } from "./BookmarkBoundaryExtension";
import { INLINE_ANCHOR_DOM_STYLE } from "./inlineAnchorDom";

setDefaultTimeout(propertyTestTimeout(5_000));

class FakeHTMLElement {
  constructor(private readonly attrs: Readonly<Record<string, string>>) {}

  getAttribute(name: string): string | null {
    return this.attrs[name] ?? null;
  }
}

const parseBookmarkBoundary = (attrs: Readonly<Record<string, string>>) => {
  const getAttrs = requireNodeType(
    schema,
    "bookmarkBoundary",
  ).spec.parseDOM?.at(0)?.getAttrs;
  if (!getAttrs) {
    throw new Error(
      "BookmarkBoundaryExtension must define parseDOM[0].getAttrs",
    );
  }
  return getAttrs(new FakeHTMLElement(attrs) as unknown as HTMLElement);
};

const getBoundaryIntegrityPlugin = (): Plugin => {
  const plugin = BookmarkBoundaryExtension()
    .onSchemaReady({ schema })
    .plugins?.at(0);
  if (!plugin) {
    throw new Error(
      "BookmarkBoundaryExtension must enforce boundary integrity",
    );
  }
  return plugin;
};

const createBoundaryDocument = () =>
  schema.node("doc", null, [
    schema.node("paragraph", null, [
      schema.node("bookmarkBoundary", {
        type: "start",
        id: 101,
        name: "range-a",
      }),
      schema.text("alpha"),
      schema.node("bookmarkBoundary", {
        type: "start",
        id: 202,
        name: "range-b",
      }),
      schema.text("beta"),
      schema.node("bookmarkBoundary", { type: "end", id: 101 }),
      schema.text("gamma"),
      schema.node("bookmarkBoundary", { type: "end", id: 202 }),
    ]),
  ]);

const expectValidBoundaryStructure = (state: EditorState): void => {
  const result = validateProseMirrorDocument(state.doc);
  expect(
    result.issues.filter(({ message }) => message.includes("Bookmark")),
  ).toEqual([]);
};

describe("BookmarkBoundaryExtension DOM round-trip", () => {
  test("copy provenance survives internal clipboard DOM but not external HTML", () => {
    const attrs = {
      type: "start",
      id: 12,
      name: "clause",
      copyOriginAncestors: [0, 2],
    } as const;
    const boundary = schema.node("bookmarkBoundary", attrs);
    const internalToken = "internal-token";
    const internalDom = bookmarkBoundaryDomAttributes(boundary, internalToken);

    expect(internalDom["data-docx-copy-origin-ancestors"]).toBe("[0,2]");
    expect(
      parseBookmarkBoundaryDom(
        new FakeHTMLElement(internalDom) as unknown as HTMLElement,
        internalToken,
      ),
    ).toEqual(attrs);
    expect(
      parseBookmarkBoundaryDom(
        new FakeHTMLElement(internalDom) as unknown as HTMLElement,
        "another-editor-token",
      ),
    ).not.toHaveProperty("copyOriginAncestors");
    expect(
      parseBookmarkBoundaryDom(
        new FakeHTMLElement({
          ...internalDom,
          "data-docx-internal-clipboard": "forged",
        }) as unknown as HTMLElement,
        internalToken,
      ),
    ).not.toHaveProperty("copyOriginAncestors");
  });

  test("rejects oversized internal copy provenance before parsing", () => {
    const attrs = {
      "data-docx-bookmark-boundary": "start",
      "data-docx-bookmark-id": "12",
      "data-docx-bookmark-name": "clause",
      "data-docx-internal-clipboard": "internal-token",
      "data-docx-copy-origin-ancestors": " ".repeat(
        MAX_REVIEW_HISTORY_ATTRIBUTE_LENGTH + 1,
      ),
    };

    expect(
      parseBookmarkBoundaryDom(
        new FakeHTMLElement(attrs) as unknown as HTMLElement,
        "internal-token",
      ),
    ).toBe(false);
  });

  test("preserves table-column bookmark bounds", () => {
    const attrs = {
      type: "start",
      id: 12,
      name: "clause",
      colFirst: 2,
      colLast: 4,
    } as const;
    const node = schema.node("bookmarkBoundary", attrs);
    const toDOM = node.type.spec.toDOM;
    if (!toDOM) {
      throw new Error("BookmarkBoundaryExtension must define toDOM");
    }

    expect(toDOM(node)).toEqual([
      "span",
      expect.objectContaining({
        "data-docx-bookmark-boundary": "start",
        "data-docx-bookmark-id": "12",
        "data-docx-bookmark-name": "clause",
        "data-docx-bookmark-col-first": "2",
        "data-docx-bookmark-col-last": "4",
        "aria-hidden": "true",
        contenteditable: "false",
        style: INLINE_ANCHOR_DOM_STYLE,
        "data-docx-internal-clipboard": expect.any(String),
      }),
    ]);
    expect(
      parseBookmarkBoundary({
        "data-docx-bookmark-boundary": "start",
        "data-docx-bookmark-id": "12",
        "data-docx-bookmark-name": "clause",
        "data-docx-bookmark-col-first": "2",
        "data-docx-bookmark-col-last": "4",
      }),
    ).toEqual(attrs);
  });

  test("rejects malformed table-column bookmark bounds", () => {
    expect(
      parseBookmarkBoundary({
        "data-docx-bookmark-boundary": "start",
        "data-docx-bookmark-id": "12",
        "data-docx-bookmark-name": "clause",
        "data-docx-bookmark-col-first": "-1",
      }),
    ).toBe(false);
    expect(
      parseBookmarkBoundary({
        "data-docx-bookmark-boundary": "start",
        "data-docx-bookmark-id": "12junk",
        "data-docx-bookmark-name": "clause",
      }),
    ).toBe(false);
  });

  test("shares one internal clipboard capability with text-box anchors", () => {
    const boundary = schema.node("bookmarkBoundary", { type: "end", id: 12 });
    const anchor = schema.node("textBoxAnchor", { anchorId: "0:0" });
    const boundaryToDOM = boundary.type.spec.toDOM;
    const anchorToDOM = anchor.type.spec.toDOM;
    if (!boundaryToDOM || !anchorToDOM) {
      throw new Error("Reconstruction atoms must define toDOM");
    }

    const boundaryDom = boundaryToDOM(boundary) as [
      string,
      Record<string, string>,
    ];
    const anchorDom = anchorToDOM(anchor) as [string, Record<string, string>];

    expect(boundaryDom[1]["data-docx-internal-clipboard"]).toBeTruthy();
    expect(anchorDom[1]["data-docx-internal-clipboard"]).toBe(
      boundaryDom[1]["data-docx-internal-clipboard"],
    );
  });
});

describe("BookmarkBoundaryExtension editing integrity", () => {
  test("removes the surviving endpoint when an edit deletes its pair", () => {
    const state = EditorState.create({
      doc: createBoundaryDocument(),
      plugins: [getBoundaryIntegrityPlugin()],
    });

    const applied = state.applyTransaction(state.tr.delete(1, 2));

    expect(applied.transactions).toHaveLength(2);
    expectValidBoundaryStructure(applied.state);
    expect(applied.state.doc.textContent).toBe("alphabetagamma");
  });

  test("preserves complete crossing pairs after ordinary text edits", () => {
    const state = EditorState.create({
      doc: createBoundaryDocument(),
      plugins: [getBoundaryIntegrityPlugin()],
    });

    const applied = state.applyTransaction(state.tr.insertText("x", 3));

    expect(applied.transactions).toHaveLength(1);
    expectValidBoundaryStructure(applied.state);
    let boundaryCount = 0;
    applied.state.doc.descendants((node) => {
      if (node.type.name === "bookmarkBoundary") {
        boundaryCount += 1;
      }
      return true;
    });
    expect(boundaryCount).toBe(4);
  });

  test.each([
    { name: "start", attrs: { type: "start", id: 90, name: "_GoBack" } },
    { name: "end", attrs: { type: "end", id: 90 } },
  ])("keeps a lone $name the document held before the edit", ({ attrs }) => {
    const state = EditorState.create({
      doc: schema.node("doc", null, [
        schema.node("paragraph", null, [
          schema.text("alpha"),
          schema.node("bookmarkBoundary", attrs),
          schema.text("beta"),
        ]),
        schema.node("blockBookmarkBoundary", { ...attrs, id: 91 }),
        schema.node("paragraph", null, [schema.text("gamma")]),
      ]),
      plugins: [getBoundaryIntegrityPlugin()],
    });

    const applied = state.applyTransaction(state.tr.insertText("x", 3));

    expect(applied.transactions).toHaveLength(1);
    expect(validateProseMirrorDocument(applied.state.doc).valid).toBe(true);
    const kept: string[] = [];
    applied.state.doc.descendants((node) => {
      if (
        node.type.name === "bookmarkBoundary" ||
        node.type.name === "blockBookmarkBoundary"
      )
        kept.push(`${String(node.attrs["type"])}:${String(node.attrs["id"])}`);
      return true;
    });
    expect(kept).toEqual([`${attrs.type}:90`, `${attrs.type}:91`]);
  });

  test("removes a lone boundary an edit brings in", () => {
    const state = EditorState.create({
      doc: createBoundaryDocument(),
      plugins: [getBoundaryIntegrityPlugin()],
    });

    const applied = state.applyTransaction(
      state.tr.insert(
        3,
        schema.node("bookmarkBoundary", {
          type: "start",
          id: 404,
          name: "inserted",
        }),
      ),
    );

    expect(applied.transactions).toHaveLength(2);
    let inserted = 0;
    applied.state.doc.descendants((node) => {
      if (node.type.name === "bookmarkBoundary" && node.attrs["id"] === 404)
        inserted += 1;
      return true;
    });
    expect(inserted).toBe(0);
  });

  test("removes ambiguous node pairs that collide with paragraph bookmark ids", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        { bookmarks: [{ id: 303, name: "paragraph-range" }] },
        [
          schema.node("bookmarkBoundary", {
            type: "start",
            id: 303,
            name: "node-range",
          }),
          schema.text("synthetic"),
          schema.node("bookmarkBoundary", { type: "end", id: 303 }),
        ],
      ),
    ]);
    const state = EditorState.create({
      doc,
      plugins: [getBoundaryIntegrityPlugin()],
    });

    const applied = state.applyTransaction(state.tr.insertText("x", 3));

    expect(applied.transactions).toHaveLength(2);
    expectValidBoundaryStructure(applied.state);
    let boundaryCount = 0;
    applied.state.doc.descendants((node) => {
      if (node.type.name === "bookmarkBoundary") {
        boundaryCount += 1;
      }
      return true;
    });
    expect(boundaryCount).toBe(0);
  });

  test("preserves paired-boundary validity under arbitrary deletion sequences", async () => {
    await fc.assert(
      fc.property(
        fc.array(fc.tuple(fc.nat(), fc.nat()), { minLength: 1, maxLength: 20 }),
        (deletions) => {
          let state = EditorState.create({
            doc: createBoundaryDocument(),
            plugins: [getBoundaryIntegrityPlugin()],
          });

          for (const [first, second] of deletions) {
            const paragraph = state.doc.firstChild;
            if (!paragraph) {
              throw new Error("Synthetic document must retain its paragraph");
            }
            const boundary = paragraph.content.size + 1;
            const from = 1 + (Math.min(first, second) % boundary);
            const to = 1 + (Math.max(first, second) % boundary);
            const applied = state.applyTransaction(state.tr.delete(from, to));
            state = applied.state;
            expectValidBoundaryStructure(state);
          }
        },
      ),
      propertyConfig(),
    );
  });
});
