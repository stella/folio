import type { Document, Paragraph } from "../../types/document";
import type { CrossingRoomOptions } from "./crossingPeers";

const paragraph = (text: string): Paragraph => ({
  type: "paragraph",
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

const HEADER = { kind: "header", rId: "rIdHeader" } as const;
const NOTE = { kind: "footnote", id: 12 } as const;

/** Rooms whose peers edit one paragraph reading `text`, by where it stands. */
export const crossingPlaces = (
  text: string,
): Record<string, CrossingRoomOptions> => ({
  "a table cell": {
    document: {
      package: {
        document: {
          content: [
            {
              type: "table",
              rows: [
                {
                  type: "tableRow",
                  cells: [{ type: "tableCell", content: [paragraph(text)] }],
                },
              ],
            },
            paragraph("After"),
          ],
        },
      },
    },
  },
  "a header": {
    target: { story: HEADER, paragraph: 0 },
    document: {
      package: {
        document: {
          content: [paragraph("Body")],
          finalSectionProperties: {
            headerReferences: [{ type: "default", rId: HEADER.rId }],
          },
        },
        headers: new Map([
          [
            HEADER.rId,
            {
              type: "header",
              hdrFtrType: "default",
              content: [paragraph(text)],
            },
          ],
        ]),
      },
    } satisfies Document,
  },
  "a footnote": {
    target: { story: NOTE, paragraph: 0 },
    document: {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                {
                  type: "run",
                  content: [
                    { type: "text", text: "Ref" },
                    { type: "footnoteRef", id: NOTE.id },
                  ],
                },
              ],
            },
          ],
        },
        footnotes: [
          { type: "footnote", id: NOTE.id, content: [paragraph(text)] },
        ],
      },
    } satisfies Document,
  },
});
