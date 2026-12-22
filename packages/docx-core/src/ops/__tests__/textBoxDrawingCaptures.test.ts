/** A drawing in a text box keys its captured markup by the part that draws the box. */
import { expect, test } from "bun:test";

import { fixtureRelationshipId } from "../../../../../test/relationshipId";
import type { BlockContent, Document, Image } from "../../model/document";
import { applyDocumentOps } from "../apply";
import { readerCapturesOf } from "../drawings";
import {
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  type OpStory,
  type SetDrawingOp,
} from "../types";

const HOST_ID = "0000C001";
const BOX_ID = "0000C002";

const picture: Image = {
  type: "image",
  rId: fixtureRelationshipId("rId5"),
  size: { width: 914_400, height: 457_200 },
  wrap: { type: "inline" },
  docPrExtensions: ['<a:ext uri="{00000000-0000-0000-0000-000000000001}"/>'],
};

const { docPrExtensions: _dropped, ...withoutExtensions } = picture;

/** A paragraph drawing a text box whose one paragraph holds the picture. */
const hostBlocks = (): BlockContent[] => [
  {
    type: "paragraph",
    paraId: HOST_ID,
    content: [
      {
        type: "run",
        content: [
          {
            type: "shape",
            shape: {
              type: "shape",
              shapeType: "rect",
              size: { width: 10, height: 10 },
              textBody: {
                content: [
                  {
                    type: "paragraph",
                    paraId: BOX_ID,
                    content: [
                      {
                        type: "run",
                        content: [{ type: "drawing", image: picture }],
                      },
                    ],
                  },
                ],
              },
            },
          },
        ],
      },
    ],
  },
];

const read = (
  stories: Pick<Document["package"], "document" | "headers" | "footnotes">,
): Document => ({
  package: {
    ...stories,
    readerCaptures: readerCapturesOf({
      document: stories.document,
      headers: stories.headers,
      footers: undefined,
      footnotes: stories.footnotes,
      endnotes: undefined,
    }),
  },
});

const HOSTS: readonly (readonly [string, OpStory, () => Document])[] = [
  [
    "body",
    OP_STORIES.MAIN,
    () => read({ document: { content: hostBlocks() } }),
  ],
  [
    "header",
    { kind: "header", rId: "rIdHeader" },
    () =>
      read({
        document: { content: [] },
        headers: new Map([
          [
            "rIdHeader",
            { type: "header", hdrFtrType: "default", content: hostBlocks() },
          ],
        ]),
      }),
  ],
  [
    "footnote",
    { kind: "footnote", id: 1 },
    () =>
      read({
        document: { content: [] },
        footnotes: [{ type: "footnote", id: 1, content: hostBlocks() }],
      }),
  ],
];

for (const [host, story, documentOf] of HOSTS)
  test(`dropping a text box picture's captured markup in the ${host} undoes`, () => {
    const original = documentOf();
    const drop: SetDrawingOp = {
      type: DOCUMENT_OP_TYPES.SET_DRAWING,
      at: { story, blockId: BOX_ID, offset: 0 },
      expected: picture,
      image: withoutExtensions,
    };
    const forward = applyDocumentOps(original, [drop]);
    if (forward.isErr()) throw forward.error;
    const undone = applyDocumentOps(
      forward.value.document,
      forward.value.inverse,
    );
    if (undone.isErr()) throw undone.error;
    expect(undone.value.document).toEqual(original);
  });
