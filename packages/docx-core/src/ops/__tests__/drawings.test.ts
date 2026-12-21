import { describe, expect, test } from "bun:test";

import { fixtureRelationshipId } from "../../../../../test/relationshipId";
import { DRAWING_RAW_XML_MODES } from "../../model/content";
import type { Document, Image, ParagraphContent } from "../../model/document";
import { applyDocumentOp } from "../apply";
import { drawingAtUnit, editableDrawings } from "../drawings";
import { paragraphLength } from "../offsets";
import { isBlockScoped } from "../sequencing/scope";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
  type SetDrawingOp,
} from "../types";

const inlinePicture: Image = {
  type: "image",
  rId: fixtureRelationshipId("rId5"),
  size: { width: 914_400, height: 457_200 },
  wrap: { type: "inline" },
  docPrName: "Picture 1",
};
const anchoredPicture: Image = {
  type: "image",
  rId: fixtureRelationshipId("rId6"),
  size: { width: 1_828_800, height: 914_400 },
  wrap: { type: "square", wrapText: "bothSides" },
  position: {
    horizontal: { relativeTo: "column", posOffset: 0 },
    vertical: { relativeTo: "paragraph", posOffset: 0 },
  },
};

const text = (value: string): ParagraphContent => ({
  type: "run",
  content: [{ type: "text", text: value }],
});

/**
 * "Logo " then, inside a hyperlink after a bookmark start, an inline picture;
 * a second paragraph opens on an anchored picture and keeps one only as raw
 * XML after a word.
 */
const pictures = (): Document => ({
  package: {
    document: {
      content: [
        {
          type: "paragraph",
          paraId: "0000B001",
          content: [
            text("Logo "),
            { type: "bookmarkStart", id: 7, name: "logo" },
            {
              type: "hyperlink",
              href: "https://example.com",
              children: [
                {
                  type: "run",
                  content: [{ type: "drawing", image: inlinePicture }],
                },
              ],
            },
            text(" end"),
          ],
        },
        {
          type: "paragraph",
          paraId: "0000B002",
          content: [
            {
              type: "run",
              content: [{ type: "drawing", image: anchoredPicture }],
            },
            text(" word"),
            {
              type: "run",
              content: [
                {
                  type: "drawing",
                  image: inlinePicture,
                  rawXml: "<w:drawing/>",
                  rawXmlMode: DRAWING_RAW_XML_MODES.PRESERVE_ONLY,
                },
              ],
            },
          ],
        },
      ],
    },
  },
});

const at = (blockId: string, offset: number) => ({
  story: OP_STORIES.MAIN,
  blockId,
  offset,
});

const resizeInline: SetDrawingOp = {
  type: DOCUMENT_OP_TYPES.SET_DRAWING,
  at: at("0000B001", 5),
  expected: inlinePicture,
  image: {
    ...inlinePicture,
    size: { width: 457_200, height: 228_600 },
    alt: "Company logo",
    title: "Logo",
  },
};
const moveAnchored: SetDrawingOp = {
  type: DOCUMENT_OP_TYPES.SET_DRAWING,
  at: at("0000B002", 0),
  expected: anchoredPicture,
  image: {
    ...anchoredPicture,
    wrap: { type: "topAndBottom" },
    position: {
      horizontal: { relativeTo: "page", alignment: "center" },
      vertical: { relativeTo: "paragraph", posOffset: 91_440 },
    },
  },
};

const applied = (document: Document, op: DocumentOp) => {
  const result = applyDocumentOp(document, op);
  if (result.isErr()) throw new Error(result.error.message);
  return result.value;
};

const reason = (document: Document, op: DocumentOp) => {
  const result = applyDocumentOp(document, op);
  return result.isErr() ? result.error.reason : "applied";
};

const imageAt = (
  document: Document,
  index: number,
  find: (content: readonly ParagraphContent[]) => ParagraphContent | undefined,
) => {
  const block = document.package.document.content.at(index);
  const item = block?.type === "paragraph" ? find(block.content) : undefined;
  const run =
    item?.type === "hyperlink"
      ? item.children.find((child) => child.type === "run")
      : item;
  const drawing =
    run?.type === "run"
      ? run.content.find((child) => child.type === "drawing")
      : undefined;
  return drawing?.type === "drawing" ? drawing.image : undefined;
};

test("the editable drawings of a paragraph are the ones found unit by unit", () => {
  for (const block of pictures().package.document.content) {
    if (block.type !== "paragraph") continue;
    const unitByUnit = Array.from(
      { length: paragraphLength(block) + 1 },
      (_, offset) => ({ offset, found: drawingAtUnit(block.content, offset) }),
    ).flatMap(({ offset, found }) =>
      found.type === "editable" ? [{ offset, image: found.image }] : [],
    );
    expect(editableDrawings(block.content)).toEqual(unitByUnit);
  }
});

describe("setDrawing", () => {
  for (const [kind, op, index, find] of [
    [
      "an inline picture inside a hyperlink",
      resizeInline,
      0,
      (content: readonly ParagraphContent[]) =>
        content.find((item) => item.type === "hyperlink"),
    ],
    [
      "an anchored picture",
      moveAnchored,
      1,
      (content: readonly ParagraphContent[]) => content.at(0),
    ],
  ] as const) {
    test(`sets ${kind} and its inverse restores it exactly`, () => {
      const original = pictures();
      const forward = applied(original, op);
      expect(imageAt(forward.document, index, find)).toEqual(op.image);
      expect(forward.touched.modified).toEqual([op.at.blockId]);
      expect(forward.inverse).toEqual([
        { ...op, expected: op.image, image: op.expected },
      ]);
      let restored = forward.document;
      for (const inverse of forward.inverse)
        restored = applied(restored, inverse).document;
      expect(restored).toEqual(original);
      expect(isBlockScoped(op)).toBe(true);
    });
  }

  test("leaves the document as it was when the image is already set", () => {
    const original = pictures();
    const same = applied(original, { ...resizeInline, image: inlinePicture });
    expect(same.document).toEqual(original);
    expect(same.inverse).toEqual([]);
  });

  test("refuses a unit that is no editable drawing, or a stale image", () => {
    expect(reason(pictures(), { ...resizeInline, at: at("0000B001", 4) })).toBe(
      "drawingNotFound",
    );
    expect(reason(pictures(), { ...resizeInline, at: at("0000B001", 6) })).toBe(
      "drawingNotFound",
    );
    expect(
      reason(pictures(), { ...resizeInline, at: at("0000B001", 40) }),
    ).toBe("drawingNotFound");
    expect(reason(pictures(), { ...resizeInline, at: at("0000B999", 5) })).toBe(
      "blockNotFound",
    );
    expect(reason(pictures(), { ...resizeInline, at: at("0000B002", 6) })).toBe(
      "invalidOperation",
    );
    expect(
      reason(pictures(), {
        ...resizeInline,
        expected: { ...inlinePicture, alt: "Old logo" },
      }),
    ).toBe("stale");
  });

  test("refuses a change of the image's media or identity fields", () => {
    const refusal = (image: Image) =>
      reason(pictures(), { ...resizeInline, image });
    const { image } = resizeInline;
    expect(refusal({ ...image, rId: fixtureRelationshipId("rId9") })).toBe(
      "invalidOperation",
    );
    expect(refusal({ ...image, id: "7" })).toBe("invalidOperation");
    expect(refusal({ ...image, src: "data:image/png;base64,AA==" })).toBe(
      "invalidOperation",
    );
  });

  test("refuses a drawing whose capture carries no fingerprint of its image", () => {
    const unprinted: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              paraId: "0000B003",
              content: [
                {
                  type: "run",
                  content: [
                    {
                      type: "drawing",
                      image: inlinePicture,
                      rawXml: "<w:drawing/>",
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    };
    expect(reason(unprinted, { ...resizeInline, at: at("0000B003", 0) })).toBe(
      "invalidOperation",
    );
  });
});
